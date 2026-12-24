
from flask import Flask, render_template, request, send_file, jsonify
import os
from datetime import datetime, date, timedelta
from openpyxl import Workbook
from io import BytesIO
import psycopg
from psycopg.rows import dict_row

app = Flask(__name__)

# DNR TRAVELS DETAILS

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

prices = [0, 50, 100, 150, 200, 250, 300, 330, 350]

buses = {
    1: "09:00",
    2: "16:00",
    3: "19:00"
}

bus_names = {
    1: "DNR Bus 1",
    2: "DNR Bus 2",
    3: "DNR Bus 3"
}

stop_minutes = [0, 30, 60, 100, 130, 145, 160, 180, 190]

TOTAL_SEATS = 44

DATABASE_URL = os.environ.get("DATABASE_URL")


# DATABASE CONNECTION

def get_db():
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL is not configured")

    db_url = DATABASE_URL.replace("postgres://", "postgresql://", 1)

    return psycopg.connect(
        db_url,
        row_factory=dict_row
    )


# CREATE DATABASE TABLES

def create_tables():
    with get_db() as connection:

        connection.execute("""
            CREATE SEQUENCE IF NOT EXISTS dnr_pnr_seq
            START WITH 1001
        """)

        connection.execute("""
            CREATE TABLE IF NOT EXISTS reservations (
                pnr INTEGER PRIMARY KEY,
                travel_date DATE NOT NULL,
                bus_id INTEGER NOT NULL,
                bus_time TEXT NOT NULL,
                payment TEXT NOT NULL
            )
        """)

        connection.execute("""
            CREATE TABLE IF NOT EXISTS passengers (
                passenger_id BIGSERIAL PRIMARY KEY,
                pnr INTEGER NOT NULL,
                name TEXT NOT NULL,
                age INTEGER NOT NULL,
                start_index INTEGER NOT NULL,
                end_index INTEGER NOT NULL,
                seat_no INTEGER NOT NULL,
                fare INTEGER NOT NULL,
                FOREIGN KEY (pnr)
                    REFERENCES reservations(pnr)
                    ON DELETE CASCADE
            )
        """)


create_tables()


# HELPER FUNCTIONS

def get_stop_time(bus_id, stop_index):
    departure = datetime.strptime(buses[bus_id], "%H:%M")
    arrival = departure + timedelta(minutes=stop_minutes[stop_index])
    return arrival.strftime("%I:%M %p")


def get_booking(pnr):

    with get_db() as connection:

        reservation = connection.execute(
            "SELECT * FROM reservations WHERE pnr = %s",
            (pnr,)
        ).fetchone()

        if not reservation:
            return None

        passengers = connection.execute("""
            SELECT * FROM passengers
            WHERE pnr = %s
            ORDER BY passenger_id
        """, (pnr,)).fetchall()

    return {
        "pnr": reservation["pnr"],
        "travel_date": reservation["travel_date"].isoformat(),
        "bus_id": reservation["bus_id"],
        "bus_name": bus_names[reservation["bus_id"]],
        "bus_time": reservation["bus_time"],
        "payment": reservation["payment"],
        "passengers": passengers,
        "total_fare": sum(p["fare"] for p in passengers)
    }


def get_booked_seats(travel_date, bus_id, start, end):

    with get_db() as connection:

        rows = connection.execute("""
            SELECT DISTINCT passengers.seat_no
            FROM passengers
            JOIN reservations
            ON passengers.pnr = reservations.pnr
            WHERE reservations.travel_date = %s
            AND reservations.bus_id = %s
            AND passengers.start_index < %s
            AND passengers.end_index > %s
        """, (travel_date, bus_id, end, start)).fetchall()

    return [row["seat_no"] for row in rows]


# AVAILABLE SEATS

@app.route("/available-seats")
def available_seats():

    travel_date = request.args.get("date", "")
    bus_id = request.args.get("bus", "")
    start = request.args.get("start", "")
    end = request.args.get("end", "")

    try:
        date.fromisoformat(travel_date)
        bus_id = int(bus_id)
        start = int(start)
        end = int(end)

        if bus_id not in buses:
            raise ValueError()

        if start < 0 or end >= len(stops) or start >= end:
            raise ValueError()

    except (ValueError, TypeError):
        return jsonify({"error": "Invalid journey details"}), 400

    booked = get_booked_seats(
        travel_date, bus_id, start, end
    )

    available = [
        seat for seat in range(1, TOTAL_SEATS + 1)
        if seat not in booked
    ]

    return jsonify({
        "booked_seats": booked,
        "available_seats": available
    })


# MASTER EXCEL DOWNLOAD

def download_excel():

    with get_db() as connection:

        rows = connection.execute("""
            SELECT
                reservations.pnr,
                reservations.travel_date,
                reservations.bus_id,
                reservations.bus_time,
                passengers.name,
                passengers.age,
                passengers.seat_no,
                passengers.start_index,
                passengers.end_index,
                passengers.fare,
                reservations.payment
            FROM reservations
            JOIN passengers
            ON reservations.pnr = passengers.pnr
            ORDER BY reservations.pnr
        """).fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "DNR Bookings"

    sheet.append([
        "PNR",
        "Journey Date",
        "Bus",
        "Departure Time",
        "Passenger Name",
        "Age",
        "Seat Number",
        "From",
        "To",
        "Fare",
        "Payment"
    ])

    for row in rows:
        sheet.append([
            row["pnr"],
            row["travel_date"],
            bus_names[row["bus_id"]],
            row["bus_time"],
            row["name"],
            row["age"],
            row["seat_no"],
            stops[row["start_index"]],
            stops[row["end_index"]],
            row["fare"],
            row["payment"]
        ])

    for column in sheet.columns:
        width = max(
            len(str(cell.value or ""))
            for cell in column
        ) + 3

        sheet.column_dimensions[
            column[0].column_letter
        ].width = width

    output = BytesIO()
    workbook.save(output)
    workbook.close()
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="DNR_Bookings.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# HOME PAGE

@app.route("/", methods=["GET", "POST"])
def home():

    message = ""
    result = None
    bookings = []
    show_all = False

    if request.method == "POST":

        action = request.form.get("action")

        # BOOK TICKET

        if action == "book":

            travel_date = request.form.get("travel_date", "")
            bus_id = request.form.get("bus_id", "")
            start = request.form.get("start", "")
            end = request.form.get("end", "")
            payment = request.form.get("payment", "")

            try:
                date.fromisoformat(travel_date)
                bus_id = int(bus_id)
                start = int(start)
                end = int(end)

                if date.fromisoformat(travel_date) < date.today():
                    raise ValueError("Past date")

                if bus_id not in buses:
                    raise ValueError("Invalid bus")

                if start < 0 or end >= len(stops) or start >= end:
                    raise ValueError("Invalid route")

                if payment not in ["Credit Card", "Debit Card"]:
                    raise ValueError("Invalid payment")

                if not names_valid(request.form):
                    raise ValueError("Passenger details missing")

                names = request.form.getlist("name[]")
                ages = request.form.getlist("age[]")
                seats = request.form.getlist("seat[]")

                if len(names) > TOTAL_SEATS:
                    raise ValueError("Too many passengers")

                clean_passengers = []
                selected_seats = []
                fare = prices[end] - prices[start]

                for i in range(len(names)):

                    name = names[i].strip()
                    age = int(ages[i])
                    seat = int(seats[i])

                    if not name:
                        raise ValueError("Enter passenger name")

                    if age < 1 or age > 120:
                        raise ValueError("Enter a valid age")

                    if seat < 1 or seat > TOTAL_SEATS:
                        raise ValueError("Invalid seat number")

                    if seat in selected_seats:
                        raise ValueError(
                            "Two passengers cannot use the same seat"
                        )

                    selected_seats.append(seat)

                    clean_passengers.append({
                        "name": name,
                        "age": age,
                        "seat": seat
                    })

                with get_db() as connection:

                    # Lock this bus and date while booking
                    lock_key = travel_date + "|" + str(bus_id)

                    connection.execute(
                        "SELECT pg_advisory_xact_lock(hashtext(%s))",
                        (lock_key,)
                    )

                    booked = connection.execute("""
                        SELECT DISTINCT passengers.seat_no
                        FROM passengers
                        JOIN reservations
                        ON passengers.pnr = reservations.pnr
                        WHERE reservations.travel_date = %s
                        AND reservations.bus_id = %s
                        AND passengers.start_index < %s
                        AND passengers.end_index > %s
                    """, (travel_date, bus_id, end, start)).fetchall()

                    booked_seats = [
                        row["seat_no"] for row in booked
                    ]

                    for seat in selected_seats:
                        if seat in booked_seats:
                            raise ValueError(
                                "Seat " + str(seat) + " is already booked"
                            )

                    pnr = connection.execute(
                        "SELECT nextval('dnr_pnr_seq') AS pnr"
                    ).fetchone()["pnr"]

                    connection.execute("""
                        INSERT INTO reservations
                        (pnr, travel_date, bus_id, bus_time, payment)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (
                        pnr,
                        travel_date,
                        bus_id,
                        buses[bus_id],
                        payment
                    ))

                    for passenger in clean_passengers:

                        connection.execute("""
                            INSERT INTO passengers
                            (pnr, name, age, start_index, end_index, seat_no, fare)
                            VALUES (%s, %s, %s, %s, %s, %s, %s)
                        """, (
                            pnr,
                            passenger["name"],
                            passenger["age"],
                            start,
                            end,
                            passenger["seat"],
                            fare
                        ))

                result = get_booking(pnr)
                message = "Tickets booked successfully!"

            except ValueError as error:
                message = str(error)

            except Exception:
                message = "Booking could not be completed. Please try again."

        # SEARCH PNR

        elif action == "search":

            pnr_text = request.form.get("pnr", "")

            if pnr_text.isdigit():
                result = get_booking(int(pnr_text))

            if result:
                message = "Ticket found!"
            else:
                message = "PNR not found."

        # SHOW ALL PNR

        elif action == "all":

            with get_db() as connection:

                rows = connection.execute("""
                    SELECT
                        reservations.pnr,
                        reservations.travel_date,
                        reservations.bus_id,
                        COUNT(passengers.passenger_id) AS passenger_count
                    FROM reservations
                    LEFT JOIN passengers
                    ON reservations.pnr = passengers.pnr
                    GROUP BY
                        reservations.pnr,
                        reservations.travel_date,
                        reservations.bus_id
                    ORDER BY reservations.pnr DESC
                """).fetchall()

            bookings = rows
            show_all = True

            if not bookings:
                message = "No bookings available."

        # CANCEL TICKET

        elif action == "cancel":

            pnr_text = request.form.get("pnr", "")

            if pnr_text.isdigit():

                with get_db() as connection:

                    cursor = connection.execute(
                        "DELETE FROM reservations WHERE pnr = %s",
                        (int(pnr_text),)
                    )

                    deleted = cursor.rowcount

                if deleted:
                    message = "Ticket cancelled successfully. Seats are now available."
                else:
                    message = "PNR not found."

            else:
                message = "Please enter a valid PNR."

        # DOWNLOAD EXCEL

        elif action == "excel":
            return download_excel()

    return render_template(
        "index.html",
        stops=stops,
        buses=buses,
        bus_names=bus_names,
        total_seats=TOTAL_SEATS,
        result=result,
        bookings=bookings,
        message=message,
        show_all=show_all
    )


def names_valid(form):
    names = form.getlist("name[]")
    ages = form.getlist("age[]")
    seats = form.getlist("seat[]")

    return (
        len(names) > 0
        and len(names) == len(ages)
        and len(names) == len(seats)
    )


# START WEBSITE

if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=False
    )
