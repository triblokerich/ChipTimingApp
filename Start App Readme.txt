RACE START APP - README
=======================

PURPOSE
-------
This application records race start times. An operator enters a competitor's
race number in a web page and presses Enter. The application records the
computer's current local time (hours, minutes and seconds) and saves the
race number and time to a CSV file.

The application runs on the computer hosting it and opens the start screen
in a web browser. It does not require a database or additional Python
packages.

REQUIREMENTS
------------
- Windows, macOS or Linux.
- Python 3 installed.
- A web browser.
- The computer's clock must show the correct time. It is used as the
  official start time.

FILES AND CSV FORMAT
--------------------
By default, the application creates and uses:

    start_times.csv

This file is saved in the same folder as the Python script. Each row has
two fields and there is no heading row:

    101,09:00:03
    57,09:00:05

The first field is the race number; the second is the recorded time.

You can specify a different CSV filename or path when starting the
application. See COMMAND-LINE OPTIONS below.

STARTING THE APPLICATION
------------------------
1. Put the Python file in the folder where you want the CSV file stored. Note, if this is a cloud based directory (eg. Onedrive or Dropbox) then the files will automatically appear on the central timing PC where the times can be loaded into the results.
2. Open Command Prompt (Windows) or a terminal.
3. Change to that folder, or open a terminal in that folder.
4. Run:

       py start_app.py

   If 'py' is not available, try:

       python start_app.py

5. The application starts and should open the start screen automatically
   in your default web browser.
6. The default browser address is:

       http://localhost:8081

Keep the command window open while using the application. Closing it or
pressing Ctrl+C stops the application.

If your Python file has a different name, use that name in the command.
For example:

       py "start_app(2).py"

USING THE START SCREEN
----------------------
1. Check that the computer clock displayed at the top of the page is correct.
2. Enter the competitor's race number in the Race number box.
3. Press Enter or click START.
4. The application records the time and displays the entry in the list.
   The newest entries appear at the top.
5. The race number field is ready for the next competitor.

Race numbers must contain digits only.

DUPLICATE RACE NUMBERS
----------------------
If a race number has already been recorded in the current batch, the
application warns you and shows the earlier time. You can cancel, or confirm
that you want to record another start for that number.

UNDO
----
Each entry in the on-screen list has an Undo button. Use it to remove an
incorrect entry. The application asks for confirmation first.

SAVE CURRENT TIMES
------------------
Click Save current times when you want to finish the current batch and
archive its CSV file.

The application:
- Saves the current entries.
- Renames the current CSV to the next available numbered filename, such as
  start_times_1.csv, then start_times_2.csv, and so on.
- Creates a new, empty start_times.csv ready for the next batch.
- Clears the on-screen list so a new batch can be recorded.

Existing numbered archive files are not overwritten; the next available
number is selected.

SAVING AND FILE LOCKS
---------------------
Entries are saved to the CSV as they are recorded. If another program
prevents the file from being written (for example, if the CSV is open in
Excel), the application keeps the entries in memory and retries saving
automatically.

A warning appears on screen while entries are waiting to be saved. Do not
close the application until the warning has cleared and the data is saved.

IMPORTANT: Do not open the live CSV file in Excel while the race is in
progress. If you need to inspect the data, open a separate copy instead.

COMMAND-LINE OPTIONS
--------------------
Optional settings include:

  py start_app.py my_race.csv
      Save to my_race.csv instead of the default start_times.csv.

  py start_app.py --title "Grays Triathlon 2026"
      Display the supplied event title at the top of the start screen.

  py start_app.py --port 8081
      Use the specified web port. The default is 8081.

  py start_app.py --no-browser
      Do not automatically open the browser. Open the address yourself.

  py start_app.py --lan
      Allow other devices on the same local network (for example, a tablet)
      to use the start screen. Other devices should browse to the host
      computer's local network IP address and the selected port. Windows
      Firewall may ask you to allow access.

Options can be combined, for example:

  py start_app.py --title "Grays Triathlon 2026" --port 8081

TROUBLESHOOTING
---------------
- Python not found: Install Python 3 and ensure it is available from the
  Command Prompt/terminal. On Windows, the 'py' command may work.
- Browser does not open: Open http://localhost:8081 manually.
- Address already in use: Another application may be using port 8081.
  Try another port, for example:
      py start_app.py --port 8082
  Then open http://localhost:8082
- CSV not saving: Check the on-screen warning and make sure the live CSV
  is not open in Excel or another program.
- Incorrect times: Check the computer's date, time and time zone settings
  before the race.

BACKING UP YOUR DATA
--------------------
After the race, copy the CSV file(s), including numbered archive files,
to a safe location. The application does not back up files automatically.

END
---
