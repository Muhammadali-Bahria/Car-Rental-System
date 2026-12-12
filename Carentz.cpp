#define NOMINMAX

#include <iostream>
#include <fstream>
#include <iomanip>
#include <sstream>
#include <string>
#include <vector>
#include <stdexcept>
#include <windows.h>
#include <shellapi.h>
#include <conio.h>
#include <cstdlib>
#include <ctime>
#include <algorithm>
#include <cctype>
#include <xlsxwriter.h>

#pragma comment(lib, "Shell32.lib")

using namespace std;

const int MAX_CARS = 100;
const int MAX_RENTALS = 300;
const double DAMAGE_PENALTY = 2500;
const double LATE_FEE = 1500;
const double DRIVER_DAILY_RATE = 1500;

struct Car
{
    int id;
    string brand;
    string model;
    string type;
    double price;
    bool available;
};

struct Rental
{
    int bookingID;
    int carID;
    string customer;
    string cnic;
    int days;
    double total;
    bool active;
    string carBrand;
    string carModel;
    string carType;
    double baseRent;
    double durationDiscount;
    double advanceDiscount;
    double taxAmount;
    string paymentMethod;
    bool advanceBooking;
    string bookingDate;
    string expectedReturnDate;
    bool withDriver;
    double driverCharge;
    int lateDays;
    double lateCharge;
    double repairCost;
    double damagePenalty;
    double finalTotal;
};

Car* cars = new Car[MAX_CARS];
Rental* rentals = new Rental[MAX_RENTALS];

int carCount = 0;
int rentalCount = 0;
int nextBookingID = 1001;

HANDLE consoleHandle = GetStdHandle(STD_OUTPUT_HANDLE);
bool cancelAction = false;

void exportExcelWorkbook();

void setColor(int color)
{
    SetConsoleTextAttribute(consoleHandle, color);
}

void clearScreen()
{
    system("cls");
}

void pauseScreen()
{
    setColor(11);
    cout << "\nPress any key to return to the main menu...";
    _getch();
    setColor(7);
}

string readInputLine()
{
    string input;                               //user ki di huivi keyboard instruction ko dekhta hai, escape, enter, backspace, aur normal characters ko handle karta hai

    while (true)
    {
        int key = _getch();

        if (key == 27)
        {
            cancelAction = true;
            cout << "\nOperation cancelled. Returning to menu...\n";
            return "";
        }
        else if (key == 13)
        {
            cout << endl;
            return input;
        }
        else if (key == 8)
        {
            if (!input.empty())
            {
                input.pop_back();
                cout << "\b \b";
            }
        }
        else if (key >= 32 && key <= 126)
        {
            input += static_cast<char>(key);
            cout << static_cast<char>(key);
        }
    }
}

int getInt(string message) // ye function enter your choice wala message show karwata hai, aur agar invalid ho result tw -99999 return kr deta hai 
{
    int value;

    while (true)
    {
        cout << message;

        string input = readInputLine();

        if (cancelAction)
            return -999999;

        stringstream ss(input);

        if (ss >> value && ss.eof())
            return value;

        cout << "Invalid input! Try again.\n";
    }
}

double getDouble(string message) // ye function enter your choice wala message show karwata hai, aur agar invalid ho result tw -1 return kr deta hai.YE VALUE KO CHECK KARTA HAI K VALID HAI YA NHI    
{
    double value;

    while (true)
    {
        cout << message;

        string input = readInputLine();

        if (cancelAction)
            return -1;

        stringstream ss(input);

        if (ss >> value && ss.eof() && value >= 0)
            return value;

        cout << "Enter a valid non-negative value!\n";
    }
}

string getText(string message)     // (FLOAT TYPE DATA) ye function enter your choice wala message show karwata hai, aur agar invalid ho result tw -1 return kr deta hai.YE VALUE KO CHECK KARTA HAI K VALID HAI YA NHI   
{                                  //SAME AS ABOVE
    while (true)
    {
        cout << message;

        string value = readInputLine();

        if (cancelAction)
            return "";

        if (!value.empty() && value.find('|') == string::npos)
            return value;

        cout << "Invalid input! Try again.\n";
    }
}

string lowerText(string value) // ye function string ko lower case me convert krta hai, aur return krta hai
{
    transform(value.begin(), value.end(), value.begin(),
        [](unsigned char c)
        {
            return static_cast<char>(tolower(c));
        });

    return value;
}

bool validCNIC(const string& cnic) // YE CHECK KRTA HAI K CNIC VALID HAI YA NHI, AGAR 13 DIGIT HAI TOH TRUE RETURN KARTA HAI, NHI TOH FALSE
{
    if (cnic.length() != 13)
        return false;

    for (char c : cnic)
    {
        if (!isdigit(static_cast<unsigned char>(c)))
            return false;
    }

    return true;
}

string getCNIC()
{
    while (true)
    {
        string cnic = getText("Enter 13-digit CNIC (without dashes): ");

        if (cancelAction)
            return "";

        if (validCNIC(cnic))
            return cnic;

        cout << "Invalid CNIC! Enter exactly 13 numeric digits.\n";
    }
}

string currentDate() // ye date bata hai k aaj ki date kya hai, aur return krta hai string me
{
    time_t now = time(nullptr);

    tm localTime{};
    localtime_s(&localTime, &now);

    char buffer[11];

    strftime(buffer, sizeof(buffer), "%Y-%m-%d", &localTime);

    return buffer;
}

bool parseDate(const string& date, tm& result)
{
    if (date.size() != 10 || date[4] != '-' || date[7] != '-')
        return false;

    for (int i = 0; i < 10; i++)
    {
        if (i != 4 && i != 7 &&
            !isdigit(static_cast<unsigned char>(date[i])))
            return false;
    }

    int y = stoi(date.substr(0, 4));
    int m = stoi(date.substr(5, 2));
    int d = stoi(date.substr(8, 2));

    if (m < 1 || m > 12 || d < 1 || d > 31)
        return false;

    result = {};
    result.tm_year = y - 1900;
    result.tm_mon = m - 1;
    result.tm_mday = d;
    result.tm_hour = 12;
    result.tm_isdst = -1;

    time_t t = mktime(&result);

    if (t == -1)
        return false;

    tm check{};
    localtime_s(&check, &t);

    return check.tm_year == y - 1900 &&
        check.tm_mon == m - 1 &&
        check.tm_mday == d;
}

string addDaysToDate(const string& date, int days)
{
    tm parsed{};

    if (!parseDate(date, parsed))
        return "Unknown";

    time_t t = mktime(&parsed) +
        static_cast<time_t>(days) * 24 * 60 * 60;

    tm result{};
    localtime_s(&result, &t);

    char buffer[11];

    strftime(buffer, sizeof(buffer), "%Y-%m-%d", &result);

    return buffer;
}

string getDateInput(string prompt)
{
    while (true)
    {
        string date = getText(prompt + " (YYYY-MM-DD): ");

        if (cancelAction)
            return "";

        tm parsed{};

        if (parseDate(date, parsed))
            return date;

        cout << "Invalid date! Use YYYY-MM-DD format.\n";
    }
}

int findCar(int id)
{
    for (int i = 0; i < carCount; i++)
    {
        if (cars[i].id == id)
            return i;
    }

    return -1;
}

int findActiveRentalIndex(int carID)
{
    for (int i = rentalCount - 1; i >= 0; i--)
    {
        if (rentals[i].carID == carID && rentals[i].active)
            return i;
    }

    return -1;
}

string bookedUntil(int carID)
{
    int index = findActiveRentalIndex(carID);

    if (index == -1)
        return "N/A";

    return rentals[index].expectedReturnDate;
}

// ---------------- EXCEL EXPORT ----------------

void writeExcelText(
    lxw_worksheet* sheet,
    lxw_row_t row,
    lxw_col_t col,
    const string& value)
{
    worksheet_write_string(sheet, row, col, value.c_str(), NULL);
}

void writeExcelNumber(
    lxw_worksheet* sheet,
    lxw_row_t row,
    lxw_col_t col,
    double value)
{
    worksheet_write_number(sheet, row, col, value, NULL);
}

void exportExcelWorkbook()
{
    lxw_workbook* workbook =
        workbook_new("CarRentalRecords.xlsx");

    if (workbook == NULL)
    {
        cout << "\nExcel workbook could not be created!\n";
        return;
    }

    lxw_worksheet* sheet =
        workbook_add_worksheet(workbook, "All Records");

    if (sheet == NULL)
    {
        cout << "\nExcel worksheet could not be created!\n";
        workbook_close(workbook);
        return;
    }

    const char* headers[] =
    {
        "Record Type",
        "Booking ID",
        "Car ID",
        "Customer",
        "CNIC",
        "Brand",
        "Model",
        "Car Type",
        "Daily Rent",
        "Booking Date",
        "Expected Return",
        "Rental Days",
        "Driver",
        "Driver Charges",
        "Payment Method",
        "Base Rent",
        "Duration Discount",
        "Advance Discount",
        "Tax",
        "Booking Total",
        "Status",
        "Late Days",
        "Late Charges",
        "Repair Cost",
        "Damage Penalty",
        "Final Total"
    };

    int columnCount = 26;

    for (int i = 0; i < columnCount; i++)
    {
        worksheet_write_string(sheet, 0, i, headers[i], NULL);
        worksheet_set_column(sheet, i, i, 18, NULL);
    }

    lxw_row_t row = 1;

    // CAR RECORDS

    for (int i = 0; i < carCount; i++)
    {
        Car& c = cars[i];

        writeExcelText(sheet, row, 0, "CAR");
        writeExcelNumber(sheet, row, 2, c.id);
        writeExcelText(sheet, row, 5, c.brand);
        writeExcelText(sheet, row, 6, c.model);
        writeExcelText(sheet, row, 7, c.type);
        writeExcelNumber(sheet, row, 8, c.price);

        writeExcelText(
            sheet, row, 20,
            c.available ? "Available" : "Booked/Rented"
        );

        row++;
    }

    // BOOKING RECORDS

    for (int i = 0; i < rentalCount; i++)
    {
        Rental& r = rentals[i];

        writeExcelText(sheet, row, 0, "BOOKING");

        writeExcelNumber(sheet, row, 1, r.bookingID);
        writeExcelNumber(sheet, row, 2, r.carID);

        writeExcelText(sheet, row, 3, r.customer);
        writeExcelText(sheet, row, 4, r.cnic);
        writeExcelText(sheet, row, 5, r.carBrand);
        writeExcelText(sheet, row, 6, r.carModel);
        writeExcelText(sheet, row, 7, r.carType);

        writeExcelNumber(sheet, row, 8, 0);

        writeExcelText(sheet, row, 9, r.bookingDate);
        writeExcelText(sheet, row, 10, r.expectedReturnDate);

        writeExcelNumber(sheet, row, 11, r.days);

        writeExcelText(
            sheet, row, 12,
            r.withDriver ? "With Driver" : "Without Driver"
        );

        writeExcelNumber(sheet, row, 13, r.driverCharge);
        writeExcelText(sheet, row, 14, r.paymentMethod);

        writeExcelNumber(sheet, row, 15, r.baseRent);
        writeExcelNumber(sheet, row, 16, r.durationDiscount);
        writeExcelNumber(sheet, row, 17, r.advanceDiscount);
        writeExcelNumber(sheet, row, 18, r.taxAmount);
        writeExcelNumber(sheet, row, 19, r.total);

        writeExcelText(
            sheet, row, 20,
            r.active ? "Active" : "Completed"
        );

        writeExcelNumber(sheet, row, 21, r.lateDays);
        writeExcelNumber(sheet, row, 22, r.lateCharge);
        writeExcelNumber(sheet, row, 23, r.repairCost);
        writeExcelNumber(sheet, row, 24, r.damagePenalty);
        writeExcelNumber(sheet, row, 25, r.finalTotal);

        row++;
    }

    lxw_error error = workbook_close(workbook);

    if (error == LXW_NO_ERROR)
    {
        cout << "\nExcel updated successfully: CarRentalRecords.xlsx\n";
    }
    else
    {
        cout << "\nExcel could not be updated. Close the Excel file if it is open.\n";
    }
}

// ---------------- SAVE DATA ----------------

void saveCars()
{
    ofstream file("cars.txt");

    if (!file)
    {
        cout << "Error saving car records!\n";
        return;
    }

    for (int i = 0; i < carCount; i++)
    {
        file << cars[i].id << "|"
            << cars[i].brand << "|"
            << cars[i].model << "|"
            << cars[i].type << "|"
            << cars[i].price << "|"
            << cars[i].available << endl;
    }

    file.close();

    exportExcelWorkbook();
}

void saveRentals()
{
    ofstream file("rentals.txt");

    if (!file)
    {
        cout << "Error saving rental records!\n";
        return;
    }

    for (int i = 0; i < rentalCount; i++)
    {
        Rental& r = rentals[i];

        file << r.bookingID << "|"
            << r.carID << "|"
            << r.customer << "|"
            << r.cnic << "|"
            << r.days << "|"
            << r.total << "|"
            << r.active << "|"
            << r.carBrand << "|"
            << r.carModel << "|"
            << r.carType << "|"
            << r.baseRent << "|"
            << r.durationDiscount << "|"
            << r.advanceDiscount << "|"
            << r.taxAmount << "|"
            << r.paymentMethod << "|"
            << r.advanceBooking << "|"
            << r.bookingDate << "|"
            << r.expectedReturnDate << "|"
            << r.withDriver << "|"
            << r.driverCharge << "|"
            << r.lateDays << "|"
            << r.lateCharge << "|"
            << r.repairCost << "|"
            << r.damagePenalty << "|"
            << r.finalTotal << endl;
    }

    file.close();

    exportExcelWorkbook();
}

// ---------------- LOAD DATA ----------------

void loadData()
{
    ifstream file("cars.txt");
    string line;

    if (!file.is_open())
    {
        const string brands[10] =
        {
            "BMW", "GMC", "SUZUKI", "TOYOTA", "TOYOTA",
            "DEEPAL", "GWM", "HONDA", "CHANGAN", "AUDI"
        };

        const string models[10] =
        {
            "2023", "2020", "2026", "2010", "2024",
            "2026", "2025", "2021", "2024", "2026"
        };

        const string types[10] =
        {
            "Sedan", "SUV", "Hatchback", "Sedan", "SUV",
            "SUV", "SUV", "Sedan", "SUV", "Sedan"
        };

        const double prices[10] =
        {
            4500, 4200, 2800, 1700, 2700,
            4000, 3700, 2700, 3700, 4200
        };

        for (int i = 0; i < 10; i++)
        {
            cars[i].id = 26806 + i;
            cars[i].brand = brands[i];
            cars[i].model = models[i];
            cars[i].type = types[i];
            cars[i].price = prices[i];
            cars[i].available = true;
        }

        carCount = 10;
        saveCars();

        cout << "10 default cars loaded successfully!\n";
    }
    else
    {
        while (getline(file, line) && carCount < MAX_CARS)
        {
            try
            {
                stringstream ss(line);
                string temp;
                Car c{};

                getline(ss, temp, '|');
                c.id = stoi(temp);

                getline(ss, c.brand, '|');
                getline(ss, c.model, '|');

                vector<string> fields;

                while (getline(ss, temp, '|'))
                    fields.push_back(temp);

                if (fields.size() == 2)
                {
                    c.type = "Other";
                    c.price = stod(fields[0]);
                    c.available = (fields[1] == "1");
                }
                else if (fields.size() >= 3)
                {
                    c.type = fields[0];
                    c.price = stod(fields[1]);
                    c.available = (fields[2] == "1");
                }
                else
                {
                    throw invalid_argument("Incomplete car record");
                }

                cars[carCount++] = c;
            }
            catch (const exception& e)
            {
                cout << "Invalid car record skipped: " << e.what() << endl;
            }
        }
    }

    file.close();

    ifstream rentalFile("rentals.txt");

    while (getline(rentalFile, line) && rentalCount < MAX_RENTALS)
    {
        try
        {
            stringstream ss(line);
            vector<string> f;
            string temp;

            while (getline(ss, temp, '|'))
                f.push_back(temp);

            Rental r{};

            if (f.size() >= 25)
            {
                int k = 0;

                r.bookingID = stoi(f[k++]);
                r.carID = stoi(f[k++]);
                r.customer = f[k++];
                r.cnic = f[k++];
                r.days = stoi(f[k++]);
                r.total = stod(f[k++]);
                r.active = (f[k++] == "1");

                r.carBrand = f[k++];
                r.carModel = f[k++];
                r.carType = f[k++];

                r.baseRent = stod(f[k++]);
                r.durationDiscount = stod(f[k++]);
                r.advanceDiscount = stod(f[k++]);
                r.taxAmount = stod(f[k++]);

                r.paymentMethod = f[k++];
                r.advanceBooking = (f[k++] == "1");

                r.bookingDate = f[k++];
                r.expectedReturnDate = f[k++];

                r.withDriver = (f[k++] == "1");
                r.driverCharge = stod(f[k++]);

                r.lateDays = stoi(f[k++]);
                r.lateCharge = stod(f[k++]);
                r.repairCost = stod(f[k++]);
                r.damagePenalty = stod(f[k++]);
                r.finalTotal = stod(f[k++]);
            }
            else
            {
                if (f.size() < 5)
                    throw invalid_argument("Incomplete old rental record");

                int k = 0;

                r.carID = stoi(f[k++]);
                r.customer = f[k++];
                r.days = stoi(f[k++]);
                r.total = stod(f[k++]);
                r.active = (f[k++] == "1");

                r.finalTotal = r.total;
                r.bookingID = nextBookingID++;
                r.cnic = "Not recorded";
                r.carType = "Other";

                if (k < (int)f.size()) r.carBrand = f[k++];
                if (k < (int)f.size()) r.carModel = f[k++];
                if (k < (int)f.size()) r.baseRent = stod(f[k++]);
                if (k < (int)f.size()) r.durationDiscount = stod(f[k++]);
                if (k < (int)f.size()) r.advanceDiscount = stod(f[k++]);
                if (k < (int)f.size()) r.taxAmount = stod(f[k++]);
                if (k < (int)f.size()) r.paymentMethod = f[k++];
                if (k < (int)f.size()) r.advanceBooking = (f[k++] == "1");
                if (k < (int)f.size()) r.bookingDate = f[k++];

                r.expectedReturnDate =
                    addDaysToDate(
                        r.bookingDate.empty() ? currentDate() : r.bookingDate,
                        r.days
                    );
            }

            rentals[rentalCount++] = r;

            if (r.bookingID >= nextBookingID)
                nextBookingID = r.bookingID + 1;
        }
        catch (const exception& e)
        {
            cout << "Invalid rental record skipped: " << e.what() << endl;
        }
    }

    rentalFile.close();

    // Rebuild the single Excel sheet after loading all records.
    exportExcelWorkbook();
}

// ---------------- FILTER / RECOMMENDATION ----------------

int editDistance(const string& a, const string& b)
{
    int rows = static_cast<int>(a.size());
    int cols = static_cast<int>(b.size());

    vector<vector<int>> dp(
        rows + 1,
        vector<int>(cols + 1, 0)
    );

    for (int i = 0; i <= rows; i++)
        dp[i][0] = i;

    for (int j = 0; j <= cols; j++)
        dp[0][j] = j;

    for (int i = 1; i <= rows; i++)
    {
        for (int j = 1; j <= cols; j++)
        {
            int deletion = dp[i - 1][j] + 1;
            int insertion = dp[i][j - 1] + 1;
            int substitution = dp[i - 1][j - 1];

            if (a[i - 1] != b[j - 1])
                substitution++;

            int best = deletion;

            if (insertion < best)
                best = insertion;

            if (substitution < best)
                best = substitution;

            dp[i][j] = best;
        }
    }

    return dp[rows][cols];
}

void filterCars()
{
    string desired =
        lowerText(getText("Enter desired car type (SUV/Sedan/Hatchback etc.): "));

    if (cancelAction)
        return;

    vector<int> matches;

    for (int i = 0; i < carCount; i++)
    {
        if (cars[i].available &&
            lowerText(cars[i].type).find(desired) != string::npos)
        {
            matches.push_back(i);
        }
    }

    if (!matches.empty())
    {
        cout << "\nMatching available cars:\n";

        for (int i : matches)
        {
            cout << "ID: " << cars[i].id
                << " | " << cars[i].brand << " " << cars[i].model
                << " | " << cars[i].type
                << " | Rs. " << cars[i].price << "/day\n";
        }

        return;
    }

    int bestDistance = 999;

    for (int i = 0; i < carCount; i++)
    {
        if (cars[i].available)
        {
            bestDistance = min(
                bestDistance,
                editDistance(desired, lowerText(cars[i].type))
            );
        }
    }

    if (bestDistance == 999)
    {
        cout << "No cars are currently available.\n";
        return;
    }

    cout << "No exact type match. Closest available type recommendation(s):\n";

    for (int i = 0; i < carCount; i++)
    {
        if (cars[i].available &&
            editDistance(desired, lowerText(cars[i].type)) == bestDistance)
        {
            cout << "ID: " << cars[i].id
                << " | " << cars[i].brand << " " << cars[i].model
                << " | " << cars[i].type
                << " | Rs. " << cars[i].price << "/day\n";
        }
    }
}

// ---------------- CAR MANAGEMENT ----------------

void displayCars()
{
    if (carCount == 0)
    {
        cout << "No cars available in records.\n";
        pauseScreen();
        return;
    }

    cout << "\n"
        << left << setw(10) << "ID"
        << setw(14) << "Brand"
        << setw(12) << "Model"
        << setw(14) << "Type"
        << setw(12) << "Rent"
        << "Status / Booked Until\n";

    cout << string(90, '-') << "\n";

    for (int i = 0; i < carCount; i++)
    {
        cout << left
            << setw(10) << cars[i].id
            << setw(14) << cars[i].brand
            << setw(12) << cars[i].model
            << setw(14) << cars[i].type
            << setw(12) << cars[i].price;

        if (cars[i].available)
        {
            setColor(10);
            cout << "AVAILABLE\n";
        }
        else
        {
            setColor(12);
            cout << "BOOKED / RENTED until "
                << bookedUntil(cars[i].id) << "\n";
        }

        setColor(7);
    }

    pauseScreen();
}

void displayAvailableCars()
{
    cout << "\n"
        << left << setw(10) << "ID"
        << setw(14) << "Brand"
        << setw(12) << "Model"
        << setw(14) << "Type"
        << setw(12) << "Daily Rent"
        << "Status\n";

    cout << string(75, '-') << "\n";

    for (int i = 0; i < carCount; i++)
    {
        cout << left
            << setw(10) << cars[i].id
            << setw(14) << cars[i].brand
            << setw(12) << cars[i].model
            << setw(14) << cars[i].type
            << setw(12) << cars[i].price;

        if (cars[i].available)
        {
            setColor(10);
            cout << "AVAILABLE\n";
        }
        else
        {
            setColor(12);
            cout << "BOOKED until " << bookedUntil(cars[i].id) << "\n";
        }

        setColor(7);
    }
}

void addCar()
{
    if (carCount >= MAX_CARS)
    {
        cout << "Car storage is full!\n";
        return;
    }

    int id = getInt("Enter Car ID: ");

    if (cancelAction)
        return;

    if (id <= 0 || findCar(id) != -1)
    {
        cout << "Invalid or duplicate Car ID!\n";
        return;
    }

    Car& c = cars[carCount];

    c.id = id;

    c.brand = getText("Enter Brand: ");
    if (cancelAction) return;

    c.model = getText("Enter Model: ");
    if (cancelAction) return;

    c.type = getText("Enter Car Type (SUV/Sedan/Hatchback etc.): ");
    if (cancelAction) return;

    c.price = getDouble("Enter Daily Rent: ");
    if (cancelAction) return;

    c.available = true;

    carCount++;

    saveCars();

    setColor(10);
    cout << "\nCar added successfully!\n";
    setColor(7);
}

void searchCar()
{
    int id = getInt("Enter Car ID to search: ");

    if (cancelAction)
        return;

    int index = findCar(id);

    if (index == -1)
    {
        cout << "Car not found!\n";
        return;
    }

    Car& c = cars[index];

    cout << "\nCar Found!\n"
        << "Brand: " << c.brand
        << "\nModel: " << c.model
        << "\nType: " << c.type
        << "\nDaily Rent: " << c.price
        << "\nStatus: ";

    if (c.available)
    {
        setColor(10);
        cout << "AVAILABLE\n";
    }
    else
    {
        setColor(12);
        cout << "BOOKED / RENTED until "
            << bookedUntil(id) << "\n";
    }

    setColor(7);
}

void updateCar()
{
    int id = getInt("Enter Car ID to update: ");

    if (cancelAction)
        return;

    int index = findCar(id);

    if (index == -1)
    {
        cout << "Car not found!\n";
        return;
    }

    cars[index].brand = getText("Enter New Brand: ");
    if (cancelAction) return;

    cars[index].model = getText("Enter New Model: ");
    if (cancelAction) return;

    cars[index].type = getText("Enter New Car Type: ");
    if (cancelAction) return;

    cars[index].price = getDouble("Enter New Daily Rent: ");
    if (cancelAction) return;

    saveCars();

    setColor(10);
    cout << "Car updated successfully!\n";
    setColor(7);
}

void deleteCar()
{
    int id = getInt("Enter Car ID to delete: ");

    if (cancelAction)
        return;

    int index = findCar(id);

    if (index == -1)
    {
        cout << "Car not found!\n";
        return;
    }

    if (!cars[index].available)
    {
        cout << "Return the car before deleting it!\n";
        return;
    }

    for (int i = index; i < carCount - 1; i++)
        cars[i] = cars[i + 1];

    carCount--;

    saveCars();

    setColor(10);
    cout << "Car deleted successfully!\n";
    setColor(7);
}

// ---------------- PDF RECEIPT AND PRINTING ----------------

string pdfEscape(string s)
{
    string out;

    for (unsigned char c : s)
    {
        if (c == '(' || c == ')' || c == '\\')
            out += '\\';

        if (c >= 32 && c <= 126)
            out += static_cast<char>(c);
        else if (c >= 128)
            out += '?';
    }

    return out;
}

bool createPDFFile(const string& filename, const vector<string>& lines)
{
    string stream;
    int y = 790;

    for (size_t i = 0; i < lines.size(); i++, y -= 34)
    {
        stream += "BT /F1 ";
        stream += (i == 0 ? "16" : "11");
        stream += " Tf 50 ";
        stream += to_string(y);
        stream += " Td (";
        stream += pdfEscape(lines[i]);
        stream += ") Tj ET\n";
    }

    string objects[6];

    objects[1] = "<< /Type /Catalog /Pages 2 0 R >>";

    objects[2] = "<< /Type /Pages /Kids [3 0 R] /Count 1 >>";

    objects[3] =
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
        "/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>";

    objects[4] =
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>";

    objects[5] =
        "<< /Length " + to_string(stream.size()) +
        " >>\nstream\n" + stream + "endstream";

    ofstream pdf(filename, ios::binary);

    if (!pdf)
        return false;

    pdf << "%PDF-1.4\n";

    vector<long> offsets(6, 0);

    for (int i = 1; i <= 5; i++)
    {
        offsets[i] = static_cast<long>(pdf.tellp());

        pdf << i << " 0 obj\n"
            << objects[i]
            << "\nendobj\n";
    }

    long xref = static_cast<long>(pdf.tellp());

    pdf << "xref\n0 6\n0000000000 65535 f \n";

    for (int i = 1; i <= 5; i++)
    {
        pdf << setw(10) << setfill('0')
            << offsets[i]
            << " 00000 n \n";
    }

    pdf << "trailer\n<< /Size 6 /Root 1 0 R >>\n"
        << "startxref\n"
        << xref
        << "\n%%EOF";

    pdf.close();

    return true;
}

void askToPrintPDF(const string& filename)
{
    cout << "\n----------------------------------------\n";
    cout << "PDF receipt saved: " << filename << "\n";
    cout << "Do you want to print this bill? (Y/N): ";

    char choice = static_cast<char>(toupper(_getch()));

    cout << choice << "\n";

    if (choice == 'Y')
    {
        HINSTANCE result = ShellExecuteA(
            NULL,
            "print",
            filename.c_str(),
            NULL,
            NULL,
            SW_SHOWNORMAL
        );

        if ((INT_PTR)result > 32)
        {
            setColor(10);
            cout << "\nPrint command sent to your default PDF application.\n";
        }
        else
        {
            setColor(12);
            cout << "\nPrinting could not be started.\n";
            cout << "Open the saved PDF and print it manually.\n";
        }

        setColor(7);
    }
    else
    {
        cout << "\nBill saved without printing.\n";
    }

    cout << "----------------------------------------\n";
}

void createPDFReceipt(const Rental& r)
{
    string filename =
        "Receipt_" + to_string(r.bookingID) + ".pdf";

    vector<string> lines =
    {
        "CAR RENTAL MANAGEMENT SYSTEM - RENTAL RECEIPT",
        "Booking ID: " + to_string(r.bookingID),
        "Customer: " + r.customer,
        "CNIC: " + r.cnic,
        "Car: " + r.carBrand + " " + r.carModel + " (" + r.carType + ")",
        "Car ID: " + to_string(r.carID),
        "Booking/Pickup Date: " + r.bookingDate,
        "Expected Return Date: " + r.expectedReturnDate,
        "Rental Days: " + to_string(r.days),
        string("Driver: ") + (r.withDriver ? "With Driver" : "Without Driver"),
        "Driver Charges: Rs. " + to_string(r.driverCharge),
        "Base Rent: Rs. " + to_string(r.baseRent),
        "Duration Discount: Rs. " + to_string(r.durationDiscount),
        "Advance Discount: Rs. " + to_string(r.advanceDiscount),
        "Tax: Rs. " + to_string(r.taxAmount),
        "Payment Method: " + r.paymentMethod,
        "TOTAL PAID: Rs. " + to_string(r.total),
        "Please keep this receipt for your records."
    };

    if (createPDFFile(filename, lines))
        askToPrintPDF(filename);
    else
        cout << "Could not create PDF receipt.\n";
}

void generateBill(const Rental& r)
{
    cout << "\n====================================================\n";

    setColor(11);
    cout << "                    RENTAL BILL\n";
    setColor(7);

    cout << "====================================================\n";

    cout << "Booking ID          : " << r.bookingID << endl;
    cout << "Customer Name       : " << r.customer << endl;
    cout << "CNIC                : " << r.cnic << endl;
    cout << "Car                 : " << r.carBrand << " " << r.carModel << endl;
    cout << "Car Type            : " << r.carType << endl;
    cout << "Car ID              : " << r.carID << endl;
    cout << "Pickup Date         : " << r.bookingDate << endl;
    cout << "Expected Return     : " << r.expectedReturnDate << endl;
    cout << "Rental Days         : " << r.days << endl;
    cout << "Driver              : "
        << (r.withDriver ? "With Driver" : "Without Driver") << endl;

    cout << fixed << setprecision(2);

    cout << "Base Rent           : Rs. " << r.baseRent << endl;
    cout << "Duration Discount   : Rs. " << r.durationDiscount << endl;
    cout << "Advance Discount    : Rs. " << r.advanceDiscount << endl;
    cout << "Driver Charges      : Rs. " << r.driverCharge << endl;
    cout << "Tax                 : Rs. " << r.taxAmount << endl;

    cout << "----------------------------------------------------\n";

    setColor(10);
    cout << "TOTAL RENT          : Rs. " << r.total << endl;
    setColor(7);

    cout << "Payment Method      : " << r.paymentMethod << endl;
    cout << "====================================================\n";

    createPDFReceipt(r);
}

// ---------------- RENT A CAR ----------------

void rentCar()
{
    if (rentalCount >= MAX_RENTALS)
    {
        cout << "Rental record storage is full!\n";
        return;
    }

    displayAvailableCars();

    cout << "\n1. Select by Car ID\n";
    cout << "2. Find by Car Type\n";

    int method = getInt("Choose car selection method: ");

    if (cancelAction)
        return;

    if (method == 2)
    {
        filterCars();

        cout << "\nEnter the ID of the car you want from the recommendations.\n";
    }
    else if (method != 1)
    {
        cout << "Invalid selection!\n";
        return;
    }

    int id = getInt("Enter Car ID: ");

    if (cancelAction)
        return;

    int index = findCar(id);

    if (index == -1)
    {
        cout << "Car not found!\n";
        return;
    }

    if (!cars[index].available)
    {
        cout << "This car is already booked/rented until "
            << bookedUntil(id) << ".\n";

        cout << "Please wait until its expected return date, then check availability again.\n";

        return;
    }

    string name = getText("Enter Customer Name: ");

    if (cancelAction)
        return;

    string cnic = getCNIC();

    if (cancelAction)
        return;

    cout << "\n1. Normal Rental\n";
    cout << "2. Advance Booking\n";

    int bookingChoice = getInt("Select Booking Type: ");

    if (cancelAction)
        return;

    if (bookingChoice != 1 && bookingChoice != 2)
    {
        cout << "Invalid booking option!\n";
        return;
    }

    bool advanceBooking = (bookingChoice == 2);

    string pickupDate =
        advanceBooking ? getDateInput("Enter Pickup Date") : currentDate();

    if (cancelAction)
        return;

    if (!advanceBooking && pickupDate < currentDate())
    {
        cout << "Invalid pickup date!\n";
        return;
    }

    int days = getInt("Enter Rental Days: ");

    if (cancelAction)
        return;

    if (days <= 0)
    {
        cout << "Invalid rental days!\n";
        return;
    }

    string expectedReturn = addDaysToDate(pickupDate, days);

    cout << "\n1. With Driver (Rs. "
        << DRIVER_DAILY_RATE << " per day)\n";

    cout << "2. Without Driver\n";

    int driverChoice = getInt("Select driver option: ");

    if (cancelAction)
        return;

    if (driverChoice != 1 && driverChoice != 2)
    {
        cout << "Invalid driver option!\n";
        return;
    }

    bool withDriver = (driverChoice == 1);

    double baseRent = cars[index].price * days;

    double durationDiscount = 0;

    if (days >= 10)
        durationDiscount = baseRent * 0.20;
    else if (days >= 5)
        durationDiscount = baseRent * 0.15;

    double afterDuration = baseRent - durationDiscount;

    double advanceDiscount =
        advanceBooking ? afterDuration * 0.05 : 0;

    double driverCharge =
        withDriver ? DRIVER_DAILY_RATE * days : 0;

    double discountedAmount =
        afterDuration - advanceDiscount + driverCharge;

    cout << "\n1. Card Payment (5% Tax)\n";
    cout << "2. Cash Payment (17% Tax)\n";

    int paymentChoice = getInt("Select Payment Method: ");

    if (cancelAction)
        return;

    string paymentMethod;
    double taxAmount = 0;

    if (paymentChoice == 1)
    {
        paymentMethod = "Card";
        taxAmount = discountedAmount * 0.05;
    }
    else if (paymentChoice == 2)
    {
        paymentMethod = "Cash";
        taxAmount = discountedAmount * 0.17;
    }
    else
    {
        cout << "Invalid payment method!\n";
        return;
    }

    Rental r{};

    r.bookingID = nextBookingID++;

    r.carID = id;
    r.customer = name;
    r.cnic = cnic;
    r.days = days;

    r.carBrand = cars[index].brand;
    r.carModel = cars[index].model;
    r.carType = cars[index].type;

    r.baseRent = baseRent;
    r.durationDiscount = durationDiscount;
    r.advanceDiscount = advanceDiscount;
    r.taxAmount = taxAmount;

    r.paymentMethod = paymentMethod;
    r.advanceBooking = advanceBooking;

    r.bookingDate = pickupDate;
    r.expectedReturnDate = expectedReturn;

    r.withDriver = withDriver;
    r.driverCharge = driverCharge;

    r.total = discountedAmount + taxAmount;
    r.active = true;

    r.lateDays = 0;
    r.lateCharge = 0;
    r.repairCost = 0;
    r.damagePenalty = 0;
    r.finalTotal = r.total;

    rentals[rentalCount++] = r;

    cars[index].available = false;

    saveCars();
    saveRentals();

    setColor(10);

    cout << "\nCar booked successfully! Booking ID: "
        << r.bookingID << "\n";

    setColor(7);

    generateBill(r);
}

// ---------------- RETURN CAR ----------------

void returnCar()
{
    int id = getInt("Enter Car ID to return: ");

    if (cancelAction)
        return;

    int index = findCar(id);

    if (index == -1)
    {
        cout << "Car not found!\n";
        return;
    }

    if (cars[index].available)
    {
        cout << "This car is not currently rented or booked!\n";
        return;
    }

    int rentalIndex = findActiveRentalIndex(id);

    if (rentalIndex == -1)
    {
        cout << "Active rental record not found!\n";
        return;
    }

    Rental* r = rentals + rentalIndex;

    cout << "Booking ID: " << r->bookingID
        << "\nCustomer: " << r->customer
        << "\nExpected Return: " << r->expectedReturnDate << endl;

    int actualDays = getInt("Enter Actual Days Used: ");

    if (cancelAction)
        return;

    if (actualDays <= 0)
    {
        cout << "Invalid number of days!\n";
        return;
    }

    r->lateDays = max(0, actualDays - r->days);

    r->lateCharge = r->lateDays * LATE_FEE;

    cout << "\nWas the car damaged?\n";
    cout << "1. Yes\n";
    cout << "2. No\n";

    int damageChoice = getInt("Select option: ");

    if (cancelAction)
        return;

    if (damageChoice != 1 && damageChoice != 2)
    {
        cout << "Invalid option!\n";
        return;
    }

    if (damageChoice == 1)
    {
        r->repairCost = getDouble("Enter Repair Cost: ");

        if (cancelAction)
            return;

        r->damagePenalty = DAMAGE_PENALTY;
    }
    else
    {
        r->repairCost = 0;
        r->damagePenalty = 0;
    }

    r->finalTotal =
        r->total +
        r->lateCharge +
        r->repairCost +
        r->damagePenalty;

    r->active = false;
    cars[index].available = true;

    saveCars();
    saveRentals();

    cout << "\n==================== RETURN BILL ====================\n";

    cout << "Booking ID          : " << r->bookingID << endl;
    cout << "Customer Name       : " << r->customer << endl;
    cout << "CNIC                : " << r->cnic << endl;
    cout << "Car                 : " << r->carBrand << " " << r->carModel << endl;
    cout << "Original Rent       : Rs. " << r->total << endl;
    cout << "Declared Days       : " << r->days << endl;
    cout << "Actual Days         : " << actualDays << endl;
    cout << "Extra Days          : " << r->lateDays << endl;
    cout << "Late Charges        : Rs. " << r->lateCharge << endl;
    cout << "Repair Cost         : Rs. " << r->repairCost << endl;
    cout << "Damage Penalty      : Rs. " << r->damagePenalty << endl;
    cout << "FINAL TOTAL         : Rs. " << r->finalTotal << endl;

    cout << "=====================================================\n";

    setColor(10);
    cout << "Car returned successfully!\n";
    setColor(7);

    // Return bill PDF and print option

    string filename =
        "Return_Receipt_" + to_string(r->bookingID) + ".pdf";

    vector<string> lines =
    {
        "CAR RENTAL MANAGEMENT SYSTEM - RETURN BILL",
        "Booking ID: " + to_string(r->bookingID),
        "Customer: " + r->customer,
        "CNIC: " + r->cnic,
        "Car: " + r->carBrand + " " + r->carModel,
        "Original Rent: Rs. " + to_string(r->total),
        "Declared Days: " + to_string(r->days),
        "Actual Days: " + to_string(actualDays),
        "Late Days: " + to_string(r->lateDays),
        "Late Charges: Rs. " + to_string(r->lateCharge),
        "Repair Cost: Rs. " + to_string(r->repairCost),
        "Damage Penalty: Rs. " + to_string(r->damagePenalty),
        "FINAL TOTAL: Rs. " + to_string(r->finalTotal)
    };

    if (createPDFFile(filename, lines))
        askToPrintPDF(filename);
    else
        cout << "Could not create return PDF receipt.\n";
}

// ---------------- BOOKING SEARCH ----------------

void searchBooking()
{
    cout << "\nSearch booking by:\n";
    cout << "1. Booking ID\n";
    cout << "2. CNIC\n";
    cout << "3. Booking/Pickup Date\n";

    int choice = getInt("Select search method: ");

    if (cancelAction)
        return;

    string key;

    if (choice == 1)
    {
        int id = getInt("Enter Booking ID: ");

        if (cancelAction)
            return;

        key = to_string(id);
    }
    else if (choice == 2)
    {
        key = getCNIC();

        if (cancelAction)
            return;
    }
    else if (choice == 3)
    {
        key = getDateInput("Enter Booking/Pickup Date");

        if (cancelAction)
            return;
    }
    else
    {
        cout << "Invalid option!\n";
        return;
    }

    bool found = false;

    for (int i = 0; i < rentalCount; i++)
    {
        Rental& r = rentals[i];

        bool match =
            (choice == 1 && to_string(r.bookingID) == key) ||
            (choice == 2 && r.cnic == key) ||
            (choice == 3 && r.bookingDate == key);

        if (match)
        {
            found = true;

            cout << "\nBooking ID: " << r.bookingID
                << " | Customer: " << r.customer
                << " | CNIC: " << r.cnic
                << " | Car: " << r.carBrand << " " << r.carModel
                << " | Pickup: " << r.bookingDate
                << " | Expected Return: " << r.expectedReturnDate
                << " | Days: " << r.days
                << " | Total: Rs. " << r.total
                << " | Status: "
                << (r.active ? "Active" : "Completed") << endl;

            if (choice == 1)
                generateBill(r);
        }
    }

    if (!found)
        cout << "No matching booking record found.\n";
}

// ---------------- VIEW RENTALS ----------------

void viewRentals()
{
    if (rentalCount == 0)
    {
        cout << "No rental records found!\n";
        return;
    }

    cout << "\n========== RENTAL RECORDS ==========\n";

    for (int i = 0; i < rentalCount; i++)
    {
        Rental& r = rentals[i];

        cout << "\nBooking ID: " << r.bookingID
            << "\nCustomer: " << r.customer
            << "\nCNIC: " << r.cnic
            << "\nCar: " << r.carBrand << " " << r.carModel
            << " (" << r.carType << ")"
            << "\nCar ID: " << r.carID
            << "\nPickup Date: " << r.bookingDate
            << "\nExpected Return: " << r.expectedReturnDate
            << "\nDays: " << r.days
            << "\nDriver: "
            << (r.withDriver ? "With Driver" : "Without Driver")
            << "\nDriver Charges: Rs. " << r.driverCharge
            << "\nBase Rent: Rs. " << r.baseRent
            << "\nDuration Discount: Rs. " << r.durationDiscount
            << "\nAdvance Discount: Rs. " << r.advanceDiscount
            << "\nPayment: " << r.paymentMethod
            << "\nTax: Rs. " << r.taxAmount
            << "\nTotal: Rs. " << r.total
            << "\nStatus: " << (r.active ? "Active" : "Completed");

        if (!r.active)
        {
            cout << "\nLate Days: " << r.lateDays
                << "\nLate Charges: Rs. " << r.lateCharge
                << "\nRepair Cost: Rs. " << r.repairCost
                << "\nDamage Penalty: Rs. " << r.damagePenalty
                << "\nFinal Total: Rs. " << r.finalTotal;
        }

        cout << "\n----------------------------------------\n";
    }

    cout << "\nExcel file: CarRentalRecords.xlsx\n";
    cout << "Worksheet: All Records\n";
}

// ---------------- SORT CARS ----------------

void sortCars()
{
    if (carCount == 0)
    {
        cout << "No cars to sort!\n";
        return;
    }

    for (int i = 0; i < carCount - 1; i++)
    {
        for (int j = 0; j < carCount - i - 1; j++)
        {
            if (cars[j].price > cars[j + 1].price)
                swap(cars[j], cars[j + 1]);
        }
    }

    cout << "\nCars sorted by daily rent!\n";

    saveCars();

    for (int i = 0; i < carCount; i++)
    {
        cout << cars[i].id
            << " | " << cars[i].brand
            << " | " << cars[i].type
            << " | Rs. " << cars[i].price << endl;
    }
}

// ---------------- MAIN MENU ----------------

int mainMenu()
{
    vector<string> options =
    {
        "Add New Car",
        "View All Cars",
        "Search Car",
        "Filter / Recommend Car Type",
        "Rent a Car",
        "Return a Car",
        "Update Car",
        "Delete Car",
        "View Rental Records",
        "Search Booking (ID / CNIC / Date)",
        "Sort Cars by Daily Rent",
        "Exit"
    };

    int selected = 0;

    while (true)
    {
        clearScreen();

        int availableCount = 0;
        int rentedCount = 0;

        for (int i = 0; i < carCount; i++)
        {
            if (cars[i].available)
                availableCount++;
            else
                rentedCount++;
        }

        setColor(11);

        cout << "====================================================\n";
        cout << "             CAR RENTAL MANAGEMENT SYSTEM\n";
        cout << "====================================================\n";

        setColor(14);

        cout << "  TOTAL CARS: " << carCount << "       ";

        setColor(10);

        cout << "AVAILABLE: " << availableCount << "       ";

        setColor(12);

        cout << "RENTED/BOOKED: " << rentedCount << "\n";

        setColor(11);

        cout << "----------------------------------------------------\n";
        cout << "                  MAIN MENU\n";
        cout << "----------------------------------------------------\n";

        for (int i = 0; i < (int)options.size(); i++)
        {
            if (i == selected)
            {
                setColor(240);
                cout << "   > " << options[i] << "\n";
                setColor(7);
            }
            else
            {
                cout << "     " << options[i] << "\n";
            }
        }

        setColor(11);

        cout << "----------------------------------------------------\n";
        cout << "  UP/DOWN: Navigate    ENTER: Select    ESC: Exit\n";

        int key = _getch();

        if (key == 0 || key == 224)
        {
            key = _getch();

            if (key == 72 && selected > 0)
                selected--;

            else if (key == 80 && selected < (int)options.size() - 1)
                selected++;
        }
        else if (key == 13)
        {
            setColor(7);
            return selected + 1;
        }
        else if (key == 27)
        {
            setColor(7);
            return 12;
        }
    }
}

// ---------------- MAIN ----------------

int main()
{
    loadData();

    while (true)
    {
        cancelAction = false;

        int choice = mainMenu();

        clearScreen();

        switch (choice)
        {
        case 1:
            addCar();
            break;

        case 2:
            displayCars();
            break;

        case 3:
            searchCar();
            break;

        case 4:
            filterCars();
            break;

        case 5:
            rentCar();
            break;

        case 6:
            returnCar();
            break;

        case 7:
            updateCar();
            break;

        case 8:
            deleteCar();
            break;

        case 9:
            viewRentals();
            break;

        case 10:
            searchBooking();
            break;

        case 11:
            sortCars();
            break;

        case 12:
            clearScreen();

            setColor(10);

            cout << "\nThank you for using Car Rental Management System!\n";

            setColor(7);

            saveCars();
            saveRentals();

            delete[] cars;
            delete[] rentals;

            return 0;
        }

        if (choice != 2 && choice != 9 && !cancelAction)
            pauseScreen();
    }

    return 0;
}