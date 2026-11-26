IPICO RACE TIMING
=================

WHAT IT IS
----------
A race-day timing program for triathlon, duathlon, aquathlon and similar
multisport events. It listens to Ipico Lite chip readers over the network,
records every time an athlete's chip crosses a timing mat, and turns those
crossings into live results - segment times (swim, T1, bike, T2, run) and
finish times - that you can show on screens or put on the web.

It runs on one Windows PC (the "timing PC") and is used through a web browser.
Everything is stored in one database file, so if the program or the PC
restarts mid-race nothing is lost, and results can be corrected while timing
carries on.

What you get:
  * Announcer screen - the latest crossing in large type (race number, name,
    point, time) for a commentator or a big display, with optional speech.
  * Results pages - by event, by age group, and by age group split into
    Female / Open. They update by themselves and can be opened on any PC or
    phone on the same network.
  * Editor - correct an athlete's times, start time or penalties.
  * Set-up screens - races, event types, readers, athletes and chip numbers.


WHAT YOU NEED
-------------
  * A Windows PC with Python 3 installed (python.org - tick "Add python.exe
    to PATH" during installation).
  * Ipico Lite readers on the same network as the PC (the program connects
    to each reader's IP address, normally on port 10000).
  * Optional: a USB / serial chip reader on the PC, for scanning chips to
    give them to race numbers.
  * Google Chrome is opened automatically if installed; any browser works.


STARTING IT
-----------
Double-click RunRace.bat. The first time, it creates its own Python
environment and installs what it needs (this takes a minute). It then starts
the program and opens the menu in Chrome at http://localhost:8080.

Leave the black program window open while you are timing. Closing it stops
the timing; start it again and carry on - everything is kept.

The menu has a card for every screen. Every screen has a HELP tab at the top
that explains what it does and, where it uses CSV files, exactly what format
they must be in. Use those for the details - this file is the overview.


FILES IN THE FOLDER
-------------------
  ipico_timing.py        the program
  RunRace.bat            starts it
  race_results.db        the database - EVERYTHING lives here (see backups)
  results\               the results pages, saved as files too
  TAGDATAGRAYS2026*.TXT  recorded reader data used by Test mode (optional)
  README.txt             this file

The older Ipico_Real_Time_Results.xlsx workbook is no longer needed. If it is
in the folder when you first start this version, it is copied into the
database once and never read again.


HOW A RACE GOES
---------------
BEFORE THE RACE (menu: "Pre Race")

 1. Races - create a race for the event (name and date) and make it the
    current race. One database holds any number of races; old ones stay
    available.
 2. Events - check the race types (Triathlon, Aquathlon, Run...) and the
    timing points where each segment ends. The built-in set suits most
    events; edit it if yours differ. A new race starts with a copy of the
    previous one's.
 3. Readers - list each reader's IP address and the timing point it covers
    (e.g. Swim Out, Bike In, Finish). A reader that sees athletes at more
    than one point is listed once per point, in the order they cross it.
 4. Athletes - add the entrants one by one or load a CSV file (download the
    template from the screen). Each athlete has a race number, name, club,
    category (Female / Open), age group and race type.
 5. Chips - tell the program which chip belongs to which race number: scan
    them with the USB reader, type them, or load a CSV file.
 6. Try it - on the Announcer screen choose "Start in test mode". It replays
    recorded reader data into a separate TEST race, so you can check the
    screens and results without touching the real race.

ON RACE DAY

 1. Make sure the readers are powered and on the network.
 2. Announcer screen - choose "Online mode". The program connects to every
    reader on the list; coloured dots show which are connected.
 3. Start times - athletes need a start time or their crossings are held
    "not counted" until one arrives. Start times can come from a start mat
    (events such as Run, where the first mat crossing is the start), from
    the Edit results screen, or by loading a CSV file of race numbers and
    times there. Once a start arrives, held crossings are counted.
 4. Show the Announcer screen and the results pages. Results appear as soon
    as athletes cross a mat.

DURING AND AFTER

  * Edit results - look up a race number to delete a bad time, add a missed
    one, change which point a time belongs to, change a start time, or add a
    penalty. Nothing is ever erased: changes can be undone.
  * If a reader was offline, or you have its data file afterwards, use
    "Offline mode" on the Announcer to load the recorded data into the real
    race.
  * Old races: open the Races screen and choose the race. Its results pages
    are built straight from the database, so a finished race shows its full
    results at any time.
  * Moving a race to another PC: Races screen > Export saves the whole race
    (athletes, chips, readers, times, starts, penalties, race types) as one
    file; Import loads it on the other PC.


USING IT FROM OTHER PCs
-----------------------
Anyone on the network can open the results pages and the Announcer by using
the timing PC's address, e.g. http://192.168.1.20:8080 (find the address with
ipconfig). Screens that change data only work on the timing PC itself. To
allow them from another PC, start the program with --admin-pin 1234 (any
PIN) and type that PIN into the page.


LOOKING AFTER YOUR DATA
-----------------------
  * Back up race_results.db: copy it somewhere safe before and after each
    event. It is the only copy of your data.
  * The program's own safety net is the database, not the screen - if a page
    shows something odd, restart the program; nothing is lost.
  * Keep the database on the timing PC's own disk if you can. In a OneDrive
    or network folder it is safe for ONE PC at a time; two PCs writing to it
    together can damage it. For several PCs use MySQL (--mysql, below).


OPTIONS (advanced)
------------------
Add these to the python line in RunRace.bat, e.g.
    python ipico_timing.py --http-port 8090 %XL%

  --http-port N          use a different web port (default 8080)
  --admin-pin PIN        allow data-changing screens from other PCs
  --db FILE              use a different database file or folder
  --mysql user:pw@host:port/db   use MySQL instead of the database file
  --html-every N         seconds between saved results-page updates (60)
  --debounce N           crossings of one chip at one reader closer than N
                         seconds count as one (20)
  --use-planned-starts   athletes with no recorded start fall back to the
                         planned start time from the athlete list
  --xlsx FILE            import an old workbook into the database (once)
  --reimport-workbook    import that workbook again
  --import-starts        copy the old workbook's StartTime tab into the
                         database
  --check-db             test the database, list its races, and exit
  --fresh                CAUTION: empties the current race's times and
                         penalties before starting


IF SOMETHING GOES WRONG
-----------------------
  * "Cannot start the web server" - the program is already running in
    another window, or port 8080 is in use. Close the other window or use
    --http-port 8090.
  * A reader shows "offline" - check its power, cable and IP address on the
    Readers screen, and that the PC can reach it on the network.
  * An athlete shows no time - check the Chips screen (is their chip
    assigned?), the Athletes screen (is their race type defined on the Events
    screen?) and Edit results (do they have a start time?).
  * A chip read but not assigned on the Chips screen - type the race number
    first, then scan the chip.
  * Results look wrong after changing race types - check the warnings at the
    top of the Events screen.
  * Anything else - open the Help tab on the screen you are using.
