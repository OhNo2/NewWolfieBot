import csv; import os; import pickle; import re; import sys
from itertools import permutations; import json; import random; import time; from datetime import datetime
from datetime import timedelta; import asyncio; import re
from typing import final; import discord
from discord import guild
import pygsheets; import traceback; from gcsa.attendee import Attendee
from pygsheets.datarange import DataRange
import requests; from discord import File, User, Webhook
from discord.ext import commands, tasks; from discord.ext.commands import Bot, Cog, CommandNotFound, Context
from discord.utils import get; from google.oauth2 import service_account;
from googleapiclient.discovery import build; from google_auth_oauthlib.flow import InstalledAppFlow; from google.auth.transport.requests import Request
from base64 import urlsafe_b64decode, urlsafe_b64encode; from email.mime.text import MIMEText; from email.mime.multipart import MIMEMultipart
from email.mime.image import MIMEImage; from email.mime.audio import MIMEAudio; from email.mime.base import MIMEBase; from mimetypes import guess_type as guess_mime_type
from gcsa.google_calendar import GoogleCalendar; import gcsa.event; import gcsa.recurrence; from gcsa.calendar import CalendarListEntry; from gcsa.event import Event
from datetime import datetime
from zoneinfo import ZoneInfo
import importlib.util; import subprocess
from urllib.parse import quote
import httpx
from wolfie_calendar_sync_discord import sync_shift_calendars_async

sys.stdout.reconfigure(line_buffering=True)

# Request all access (permission to read/send/receive emails, manage the inbox, and more)
SCOPES = ['https://mail.google.com/',]
our_email = 'wolfie.seawolf.bot@gmail.com'

SERVICE_SCOPES = ['https://www.googleapis.com/auth/calendar','https://www.googleapis.com/auth/drive']
SERVICE_ACCOUNT_FILE = "pygsheets_key.json"

credentials = service_account.Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SERVICE_SCOPES)
gc = GoogleCalendar('eumlsmdr2asjjrjm6q3vm3a5r8@group.calendar.google.com',credentials=credentials)
pto = GoogleCalendar('ec0f568262d866fb5c60e5b5b436671325a522c6eab10faa23c6b9dfb408f02d@group.calendar.google.com',credentials=credentials)
calendar = gc.get_calendar('eumlsmdr2asjjrjm6q3vm3a5r8@group.calendar.google.com')

drive_service = build('drive','v3',credentials=credentials)
on_campus_folder = "1dkCob5yRAM-E0o1WF7ePOtc5D3O2DzhX" #UNTIL January 2027
off_campus_folder = "1JlQM-90doviNU3M9vbZuNjreAtH4Jkzp" #UNTIL January 2027
sport_game_folder = "1S9PLwWuO7Ym0zTgk2VN67PJp_ZIwMxpd" #UNTIL January 2027

# Load OpenCloud configuration
with open("opencloud_creds.json", "r") as f:
    OPEN_CLOUD_CREDS = json.load(f)

OPEN_CLOUD_USERNAME = OPEN_CLOUD_CREDS["username"]
OPEN_CLOUD_APP_TOKEN = OPEN_CLOUD_CREDS["app_token"]
OPEN_CLOUD_WEBDAV_URL = OPEN_CLOUD_CREDS["webdav_url"]

print("Calendars:")
for calendar in gc.get_calendar_list():
    print(calendar)
print("Events:")
for event in gc:
    print(event)
print("done")

version = f'1.5.1'
signature = f'James D. Boglioli'
name = "Alpha Wolf"
Project_Maintainer = "James Boglioli (James.Boglioli@StonyBrook.edu)"
Marketing_Director = "Andrea Lebedinski (Andrea.Lebedinski@stonybrook.edu)"
Management_Emails = "James.Boglioli@stonybrook.edu, Andrea.Lebedinski@stonybrook.edu"

event_confirmation_days = 2

DISCORD_TOKEN = open("bot_token.txt","r")
DISCORD_TOKEN = DISCORD_TOKEN.read()

DEV_TOKEN = ""
try:
    DEV = open("dev_token.txt","r")
    DEV_TOKEN = DEV.read()
except:
    DEV_TOKEN = "False"


TOKEN = DISCORD_TOKEN
description = f'Slash Commands Supported - V {version} By: {signature}'

intents = discord.Intents.default(); intents.members = True
client = commands.Bot(command_prefix = ">", intents=intents)
bot = commands.Bot(command_prefix='>', description=description, intents=discord.Intents.all(), case_insensitive=True, help_command=None)

gsclient = pygsheets.authorize(service_file='pygsheets_key.json'); gsheet = gsclient.open_by_key('1n_zqs13W4IsMAAvnX12I-sFmKtS6tfTpI4_8dnym58Q')
PTOsheet = gsclient.open_by_key('1yLufq6ZppMDydmZ9ftmnuUzduqNib6Qv_p09R_3Ap2A')
api = gsclient.open_by_key("1Qi8egVV5cS5G_9WTi94A6B6ZxmThePRt54I6fXYsOGE")
datastore = gsclient.open_by_key("1OCOKYLDeD_VcysQMJrD1LpgAOjx-ABtV2D-2yWvbi28")
datastore_output = datastore.worksheet_by_title("Long-Term Output")



contact_info = gsheet.worksheet_by_title('WOLFIE CONTACT INFO')
wolfie_schedule = gsheet.worksheet_by_title('SCHEDULE')
weekapi = api.worksheet_by_title('WeeklyEvents')
PTOlist = PTOsheet.worksheet_by_title("Formatted Data")

week_events = {}
body_dict = {"body":""}

def getOSdatetime() -> str:
    print(os.name)
    if os.name == "nt":
        print("#")
        return "#"
    else: 
        print("-")
        return "-"

monthvar = getOSdatetime()
on_ready_status = {"status":0}

@bot.event
async def on_ready(): #Has error handling
    try:
        if DEV_TOKEN == "False" and utils.AutoUpdate.is_running() == False: utils.AutoUpdate.start()
        else: print("This is a DEV environment")
        if gcal.iterate_events.is_running() == False: gcal.iterate_events.start()
        if gcal.timeoff.is_running() == False: gcal.timeoff.start()
        if wolfie_calendar_sync.is_running() == False: wolfie_calendar_sync.start()
        if delete_old_sheets.is_running() == False: delete_old_sheets.start(datastore,datastore_output)
        server = bot.get_guild(901724465476546571)
        await bot.change_presence(activity=discord.Activity(type=discord.ActivityType.watching, name=f"The Wolfie Team"))
        print("Wolfie is Watching")
        chan2 = bot.get_channel(1112127760740130876)
        if on_ready_status["status"] == 0: await chan2.send(f"Wolfie Has Restarted on Version {version}")
        on_ready_status["status"] += 1
    except Exception:
        await utils.ErrorHandler(Exception,"Startup")
    #await utils.createRemoteFolder(folderName="TEST",parentID=on_campus_folder)
    #await main()

_opencloud_auth_state = {
    "circuit_open_until": 0.0,
}
_OPENCLOUD_CIRCUIT_COOLDOWN = 300  # 5 min pause after a 401/403

def opencloud_auth_blocked() -> bool:
    """True if we're in a cooldown after a recent 401/403, to avoid hammering
    a server that's likely rate-limiting/throttling us rather than rejecting
    a genuinely bad credential."""
    return time.time() < _opencloud_auth_state["circuit_open_until"]

def trip_opencloud_auth_breaker():
    _opencloud_auth_state["circuit_open_until"] = time.time() + _OPENCLOUD_CIRCUIT_COOLDOWN
    print(f"[opencloud] 401/403 received — pausing all OpenCloud requests for {_OPENCLOUD_CIRCUIT_COOLDOWN}s")

class utils:
    async def TimeCheck(timeStart, timeEnd, day = "NA") -> bool:                # SHOULD USE FORMAT '6:00AM' OR '11:00PM' and 0-6 for Mon - Sun
        today = datetime.today().weekday()                                      # gets current day of the week
        if day != "NA":                                                         # checks if a day variable is added to the timecheck
            if today == day: dychk = True                                       # checks if the current day is the correct day to run
            else: dychk = False                                                 # what to do if it is not the correct day
        else: dychk = True                                                      # what to do if there is no daycheck
        now = datetime.now()                                                    # saves the current time
        timeNow = now.strftime('%H:%M:%S')                                      # converts the current time into readable format
        timeEnd = datetime.strptime(timeEnd, "%I:%M%p")                         # converts the end time into readable and comparable format
        timeStart = datetime.strptime(timeStart, "%I:%M%p")                     # converts the start time to readable and comparable format
        timeNow = datetime.strptime(timeNow, "%H:%M:%S")                        # converts the now time into a comparable format
        if timeStart < timeEnd:                                                 # checks if the start time is less than the end time
            return timeNow > timeStart and timeNow < timeEnd and dychk          # returns True if time is between start and end
        else:                                                                   # checks if end is less than start time (overlapping midnight)
            return dychk and (timeNow > timeStart or timeNow < timeEnd)         # returns True if time is between start and end

    async def GetEmailList() -> str:                                            # RETURNS ALL THE CURRENT WOLFIE STAFF EMAIL ADDRESSES
        x = 4                                                                   # sets starting value to begin with Maria
        value = "1"; email_list = ""                                            # sets up needed variables
        while value != "":                                                      # loops while emails are detected in list
            value = contact_info.cell(f"F{x}").value                            # gets the email from list
            if x != 5:                                                          # 
                email_list = email_list + ", " + value                          # adds new value and parenthesis
            else:                                                               # 
                email_list = value                                              # adds the first email
            x += 1                                                              # adds one to x to go down the list of emails
            value = contact_info.cell(f"F{x}").value                            # updates value again
        return email_list                                                       # returns email list to the outside function as a string

    async def wkday(date) -> str:                                               # Returns the current weekday of the day
        today = datetime.today()                                                # gets todays date
        chk = today.strftime(f"%{monthvar}m/%d/%Y").split("/")                   # turns todays date into a string and splits by /
        date = date.split("/")                                                  # splits the date by /
        if date[0] >= chk[0]:                                                   # checks if the month is greater or less than current month
            day = datetime.strptime(f"{date[0]}/{date[1]}/{chk[2]}","%m/%d/%Y") # sets date to have current year
        else:                                                                   # 
            day = datetime.strptime(f"{date[0]}/{date[1]}/{chk[2]+1}","%m/%d/%Y")#sets date tp have year after current year
        wkday = day.weekday()                                                   # gets the weekday value of the requested day
        if wkday == 0: return "Monday"                                          # here down returns correct date for day given by wkday
        elif wkday == 1: return "Tuesday"                                       #
        elif wkday == 2: return "Wednesday"                                     #
        elif wkday == 3: return "Thursday"                                      #
        elif wkday == 4: return "Friday"                                        #
        elif wkday == 5: return "Saturday"                                      #
        elif wkday == 6: return "Sunday"                                        #

    async def GetDate(date) -> datetime.date:                                   # Returns datetime object from a date in format '8/21'
        today = datetime.today()                                                # gets date of today
        chk = today.strftime(f"%{monthvar}m/%d/%Y").split("/")                  # splits string of today
        date = date.split("/")                                                  # splits date in question
        if date[0] >= chk[0]:                                                   # compares month value of both dates
            day = datetime.strptime(f"{date[0]}/{date[1]}/{chk[2]}","%m/%d/%Y") # sets year to current year
        else:                                                                   #
            day = datetime.strptime(f"{date[0]}/{date[1]}/{chk[2]+1}","%m/%d/%Y")#sets year to next year
        return day                                                              # returns date of day in question

    async def DateTimeCombine(date_str, time_str) -> datetime:
        mytime = datetime.strptime(time_str, '%H:%M').time()
        date_obj = datetime.strptime(date_str, '%m/%d/%Y')
        
        # Combine them into a naive datetime first
        mydatetime = datetime.combine(date_obj, mytime)
        
        # Attach the New York timezone (this handles DST automatically)
        return mydatetime.replace(tzinfo=ZoneInfo("America/New_York"))

    async def ZeropadDatetime(typ:str,string:str) -> str:                       # Takes input as D or T
        if typ.lower() == 't':
            string = string.split(":")
            if len(string[0]) == 1:
                string[0] = "0" + string[0]
            string = string[0] + ":" + string[1]
        elif typ.lower() == 'd':
            string = string.split("/")
            if len(string[0]) == 1:
                string[0] = "0" + string[0]
            if len(string[1]) == 1:
                string[1] = "0" + string[1]
            if len(string[2]) != 4: raise TypeError("The Year is invalid")
            string = string[0] + "/" + string[1] + "/" + string[2]
        else: raise TypeError("Only D or T (date or time) are allowed")
        print(string)
        return string

    async def Convert24h(time) -> str:
        if "pm" in time.lower() and "12:" not in time:
            time = time.split(":")
            time[0] = str(int(time[0]) + 12)
            time[1] = time[1].lower().replace(" ","").replace("pm","")
        elif "am" in time.lower() and "12:" in time:
            time = time.split(":")
            time[0] = "00"
            time[1] = time[1].lower().replace(" ","").replace("am","")
        else:
            time = time.lower().replace("am","").replace("pm","").replace(" ","")
            time = time.split(":")
        time = str(time[0] + ":" + time[1])
        print(time)
        return time

    async def GetAcademicYear() -> str:
        currentMonth = datetime.now().month
        currentYear = datetime.now().year
        year = int(str(currentYear)[2:])
        if int(currentMonth) > 6: yearstr = str(year) + "-" + str(year + 1)
        else: yearstr = str(year-1) + "-" + str(year)
        return yearstr

    async def ErrorHandler(exception,task):
        # Function works as follows:
        # try: 1/0
        # except Exception: await utils.ErrorHandler(Exception,"Current Function") 
        e = traceback.format_exc(1900)
        chan = bot.get_channel(1112127760740130876)
        await chan.send(f"***Error Detected in {task}:***```{e}```")

    async def get_service(api_name, api_version, scopes, key_file_location):
        """Get a service that communicates to a Google API.

        Args:
            api_name: The name of the api to connect to.
            api_version: The api version to connect to.
            scopes: A list auth scopes to authorize for the application.
            key_file_location: The path to a valid service account JSON key file.

        Returns:
            A service that is connected to the specified API.
        """
        credentials = service_account.Credentials.from_service_account_file(
        key_file_location)
        scoped_credentials = credentials.with_scopes(scopes)
        # Build the service object.
        service = build(api_name, api_version, credentials=scoped_credentials)
        return service

    def sanitize_folder_name(name: str) -> str:
        # Replace newlines, tabs, and other whitespace with a normal space
        name = re.sub(r'\s+', ' ', name)
    
        # Remove ASCII control characters except normal printable characters
        name = ''.join(
            char for char in name
            if ord(char) >= 32 and ord(char) != 127
        )
    
        # Prevent path traversal / accidental subdirectories
        name = name.replace('/', ' ').replace('\\', ' ')
    
        # Clean up spaces created by replacements
        name = re.sub(r' +', ' ', name)
    
        return name.strip()
    
    async def createRemoteFolder(folderName, parentID = None):
        # Create a folder on Drive, returns the newely created folders ID
        body = {
          'name': folderName,
          'mimeType': "application/vnd.google-apps.folder"
        }
        if parentID:
            body['parents'] = [parentID]
        root_folder = drive_service.files().create(body = body).execute()
        return root_folder['id']

    async def createEventFolder(
        event_name,
        event_date,
        event_type="on_campus/off_campus/sports_event",
        spotter="",
        client=None,
    ):
        # Assumes event_date is in YYYY-MM-DD format.
        year = str(event_date)[:4]
        season_folder = f"{year} Season"
    
        # Create the event folder name
        folder_name = f"{event_date.replace('-',' ').replace('/',' ')} - {event_name.replace('-',' ').replace('/',' ')}"
        folder_name = utils.sanitize_folder_name(folder_name)
    
        # Process spotter names
        spotter_name = ""
    
        if spotter != "":
            spotter_list = spotter.replace("\n", " ").split(" ")
            spotter_list = list(filter(lambda x: len(x) > 0, spotter_list))
    
            xp = round(len(spotter_list) / 2)
            xpp = 2
    
            spotter_name = spotter_list[0]
    
            while xpp <= xp:
                spotter_name = spotter_name + ", " + spotter_list[xpp]
                xpp += 2
    
        # Determine the event-type folder
        if event_type == "on_campus":
            parent_folder = "On Campus"
        elif event_type == "off_campus":
            parent_folder = "Off Campus"
        elif event_type == "sports_event":
            parent_folder = "Sports"
        else:
            raise ValueError(
                f"Invalid event_type: {event_type}. "
                "Expected on_campus, off_campus, or sports_event."
            )
        # ... unchanged folder_name / spotter_name / folders logic ...
    
        base_url = OPEN_CLOUD_WEBDAV_URL.rstrip("/")
        season_path = quote(season_folder, safe="")
        parent_path = quote(parent_folder, safe="")
        event_path = quote(folder_name, safe="")
    
        folders = [
            season_path,
            f"{season_path}/{parent_path}",
            f"{season_path}/{parent_path}/{event_path}",
            f"{season_path}/{parent_path}/{event_path}/Photos",
        ]
    
        owns_client = client is None
        if owns_client:
            client = httpx.AsyncClient(
                auth=(OPEN_CLOUD_USERNAME, OPEN_CLOUD_APP_TOKEN),
                timeout=30.0,
            )
    
        try:
            for i, folder in enumerate(folders):
                if i > 0:
                    await asyncio.sleep(1)  # stagger even within one event
                url = f"{base_url}/{folder}/"
                last_exc = None
                for attempt in range(3):
                    if opencloud_auth_blocked():
                        raise RuntimeError("OpenCloud auth is in cooldown after a recent 401/403; skipping this run.")
                    try:
                        response = await client.request("MKCOL", url)
                        if response.status_code in (201, 405):
                            break
                        elif response.status_code in (401, 403):
                            trip_opencloud_auth_breaker()
                            last_exc = RuntimeError(f"Auth failed creating '{folder}': HTTP {response.status_code} - {response.text}")
                            break  # don't retry against a credential/server state we just flagged as bad
                        else:
                            last_exc = RuntimeError(f"Failed to create OpenCloud folder '{folder}': HTTP {response.status_code} - {response.text}")
                    except httpx.RequestError as e:
                        last_exc = RuntimeError(f"Network error creating OpenCloud folder '{folder}': {e}")
                    await asyncio.sleep(2 * (attempt + 1))
                else:
                    raise last_exc
        finally:
            if owns_client:
                await client.aclose()
    
        return (
            f"{base_url}/"
            f"{season_path}/"
            f"{parent_path}/"
            f"{event_path}/"
            f"Photos/"
        )

    @tasks.loop(minutes=60)
    async def AutoUpdate() -> bool:
        timecheck1 = await utils.TimeCheck('3:00am','3:15am')
        timecheck2 = await utils.TimeCheck('4:00am','4:15am')
        timecheck3 = await utils.TimeCheck('12:00am','12:15am')
        timecheck4 = await utils.TimeCheck('2:00am','2:15am')
        if timecheck1 == False and timecheck2 == False and timecheck3 == False and timecheck4 == False:
            print("Looking For Updates...")
            nl = '\n'
            qint = random.randint(1,2000)
            update_url = f"https://raw.githubusercontent.com/OhNo2/NewWolfieBot/main/bot.py?v={qint}"
            version_url = f"https://raw.githubusercontent.com/OhNo2/NewWolfieBot/main/version.txt?v={qint}"
            r = requests.get(update_url,allow_redirects=True)
            await asyncio.sleep(0)
            v = requests.get(version_url,allow_redirects=True)
            await asyncio.sleep(0)
            ver = v.text.replace('"',"").replace(nl,"").split(" = ")[1]
            if ver != version:
                print("Update Available, Downloading...")
                chan2 = bot.get_channel(1112127760740130876)
                await chan2.send(f"Update Found! Automatically Updating to Version {ver}")
                await asyncio.sleep(0)
                open('bot.py','wb').write(r.content)
                await asyncio.sleep(0)
                sys.exit()
                #try:
                #    os.execv(__file__,sys.argv)
                #except:
                #    os.execv(sys.executable, ['python'] + sys.argv)
            else:
                print("Alpha Wolf is Up to Date!")


ARRAYFORMULA_COLUMNS = ["I","J","K","L","M","N","R","S"]
PERCENT_COLUMNS = ["F","G","H"]

def col_letter_to_index(col_letter: str) -> int:
    """Convert Excel-style column letter (A, B, ..., AA, etc.) to 0-based index."""
    col_letter = col_letter.upper()
    index = 0
    for char in col_letter:
        index = index * 26 + (ord(char) - ord('A') + 1)
    return index - 1  # 0-based index

@tasks.loop(minutes=15)
async def wolfie_calendar_sync():
    today = datetime.now().strftime("%m/%d/%Y")
    timecheck = await utils.TimeCheck('2:00am','2:15am')
    if DEV_TOKEN != "False": timecheck = True
    if timecheck == True:
        try:
            print("Starting Wolfie calendar synchronization...")
            results = await sync_shift_calendars_async()
            total_created = sum(result.created for result in results)
            total_deleted = sum(result.deleted for result in results)
            print(f"Wolfie calendar sync completed. "
                f"Calendars processed: {len(results)} | "
                f"Events created: {total_created} | "
                f"Events deleted: {total_deleted}"
            )
        except Exception: 
            await utils.ErrorHandler(Exception,"Main Loop (iterate_events)")

@wolfie_calendar_sync.before_loop
async def before_wolfie_calendar_sync():
    await bot.wait_until_ready()

@tasks.loop(minutes=15)
async def delete_old_sheets(spreadsheet: pygsheets.Spreadsheet, long_term_ws: pygsheets.Worksheet, days_old=90):
    """
    Deletes sheets older than `days_old` and updates the Long-Term Output sheet.
    Only replaces formulas with values for rows that correspond to deleted sheets.
    Preserves all formulas elsewhere.
    """
    timecheck = False
    timecheck = await utils.TimeCheck('3:00am','3:15am')
    if DEV_TOKEN != "False": timecheck = True
    if timecheck == False: return
    today = datetime.today()
    cutoff_date = today - timedelta(days=days_old)

    print(f"[DEBUG] Today's date: {today.strftime('%m/%d/%Y')}")
    print(f"[DEBUG] Cutoff date for deletion: {cutoff_date.strftime('%m/%d/%Y')}")

    # ---------- STEP 1: Determine which sheets to delete ----------
    def get_sheets_to_delete():
        all_sheets = spreadsheet.worksheets()
        sheets_to_delete = []
        for sheet in all_sheets:
            sheet_name = sheet.title
            if sheet_name in ["Long-Term Output", "TEMPLATE", "Last 90 Days"]:
                continue
            try:
                sheet_date = datetime.strptime(sheet_name, "%m/%d/%y")
            except ValueError:
                continue
            if sheet_date < cutoff_date:
                sheets_to_delete.append(sheet_name)
        return sheets_to_delete

    sheets_to_delete = await asyncio.to_thread(get_sheets_to_delete)
    if not sheets_to_delete:
        print("[DEBUG] No sheets to delete.")
        return
    print(f"[DEBUG] Sheets marked for deletion: {sheets_to_delete}")

    # ---------- STEP 2: Read Long-Term Output (values + formulas) ----------
    def get_long_term_cells():
        return long_term_ws.get_values("A1", "H", returnas="cell", include_tailing_empty=False)

    cell_grid = await asyncio.to_thread(get_long_term_cells)
    print(f"[DEBUG] Retrieved {len(cell_grid)} rows from Long-Term Output")

    # ---------- STEP 3: Identify and prepare updated rows ----------
    rows_to_update = []
    formulas_replaced = 0

    for r, row in enumerate(cell_grid):
        if not row:
            continue
        sheet_name = row[0].value
        if sheet_name in sheets_to_delete:
            # Build replacement row (values only, B-H)
            row_values = [c.value for c in row[:8]]  # A–H values
            # Replace any formulas with their current values (B–H)
            for c in range(1, len(row_values)):
                if row[c].formula:
                    row_values[c] = row[c].value
                    formulas_replaced += 1
            rows_to_update.append((r + 1, row_values))  # store row index + data

    print(f"[DEBUG] Rows to update: {len(rows_to_update)}, formulas replaced: {formulas_replaced}")

    # ---------- STEP 4: Write only modified rows back ----------
    async def update_long_term_output():
        for row_num, row_values in rows_to_update:
            cell_range = f"A{row_num}:H{row_num}"
            print(f"[DEBUG] Updating {cell_range} for deleted sheet row {row_num}")
            await asyncio.to_thread(long_term_ws.update_values, cell_range, [row_values])

    await update_long_term_output()

    # ---------- STEP 5: Delete the old sheets ----------
    async def delete_sheets():
        for sheet_name in sheets_to_delete:
            print(f"[DEBUG] Deleting sheet: {sheet_name}")
            sheet = spreadsheet.worksheet_by_title(sheet_name)
            await asyncio.to_thread(spreadsheet.del_worksheet, sheet)

    await delete_sheets()

    print("[DEBUG] Deletion process complete.")

class gcal:
    async def create_event(title:str,date:str,start_time:str,end_time:str,signups:str,description:str,end_date:str="NA",calSelect="gc"):
        if end_date == "NA":
            if start_time.lower() != "all day":
                start_time = await utils.ZeropadDatetime("T",start_time)
                end_time = await utils.ZeropadDatetime("T",end_time)
                date = await utils.ZeropadDatetime("D",date)
                start = await utils.DateTimeCombine(date,start_time)
                end = await utils.DateTimeCombine(date,end_time)
            else:
                date = await utils.ZeropadDatetime("D",date)
                start = datetime.strptime(date,f'%m/%d/%Y')
                end = datetime.strptime(date,f'%m/%d/%Y')
        else:
            if start_time.lower() != "all day":
                start_time = await utils.ZeropadDatetime("T",start_time)
                end_time = await utils.ZeropadDatetime("T",end_time)
                start_date = await utils.ZeropadDatetime("D",date)
                end_date = await utils.ZeropadDatetime("D",end_date)
                start = await utils.DateTimeCombine(start_date,start_time)
                end = await utils.DateTimeCombine(end_date,end_time)
            else:
                start_time = await utils.ZeropadDatetime("T",start_time)
                end_time = await utils.ZeropadDatetime("T",end_time)
                date = await utils.ZeropadDatetime("D",date)
                end_date = await utils.ZeropadDatetime("D",end_date)
                start = await utils.DateTimeCombine(date,start_time)
                end = await utils.DateTimeCombine(end_date,end_time)
                
        event = Event(title,start,end,location=signups,description=description)
        if calSelect == "gc": 
            evt = gc.add_event(event)
            evt = evt.event_id
        elif calSelect == "pto": 
            evt = pto.add_event(event)
            evt = evt.event_id
        else: evt = "x"
        print(str(evt))
        print(f"Event titled {title} added to calendar")
        return evt

    async def update_event(event,row:int,title:str,date:str,start_time:str,end_time:str,signups:str,description:str):
        pass

    async def delete_event():
        pass

    @tasks.loop(minutes=15)
    async def iterate_events():
        """
        Synchronizes SCHEDULE with Google Calendar.
        Performance improvements:
        - One bulk read of the schedule.
        - Batched contiguous spreadsheet writes.
        - Separate rate limiters for Sheets reads, Sheets writes,
          and Calendar requests.
        - Synchronous Google API calls run in worker threads.
        - Completed rows are queued and deleted only after processing.
        - Deletions occur from bottom to top to preserve row positions.
        Requester satisfaction emails have been removed.
        """
        # ============================================================
        # RATE LIMITER
        # ============================================================
        class AsyncRateLimiter:
            def __init__(self, requests_per_minute):
                self.interval = 60.0 / requests_per_minute
                self.lock = asyncio.Lock()
                self.next_request = 0.0
            async def acquire(self):
                async with self.lock:
                    now = asyncio.get_running_loop().time()
                    wait_time = self.next_request - now
                    if wait_time > 0:
                        await asyncio.sleep(wait_time)
                    self.next_request = (
                        asyncio.get_running_loop().time()
                        + self.interval
                    )
        # Conservative initial limits.
        sheets_read_limiter = AsyncRateLimiter(30)
        sheets_write_limiter = AsyncRateLimiter(30)
        calendar_limiter = AsyncRateLimiter(30)
        async def sheets_read(function, *args, **kwargs):
            await sheets_read_limiter.acquire()
            return await asyncio.to_thread(
                lambda: function(*args, **kwargs)
            )
        async def sheets_write(function, *args, **kwargs):
            await sheets_write_limiter.acquire()
            return await asyncio.to_thread(
                lambda: function(*args, **kwargs)
            )
        def google_error_status(error):
            """Return the HTTP status for a Google API error, if available."""
            response = getattr(error, "resp", None)
            status = getattr(response, "status", None)
            if status is None:
                status = getattr(error, "status_code", None)
            try:
                return int(status) if status is not None else None
            except (TypeError, ValueError):
                return None
        def is_transient_google_error(error):
            """Identify errors that are reasonable to retry."""
            status = google_error_status(error)
            if status in (429, 500, 502, 503, 504):
                return True
            # Transport failures can occur before Google returns an HTTP
            # response. Do not retry arbitrary programming/data exceptions.
            return isinstance(
                error,
                (TimeoutError, ConnectionError, OSError)
            )
        def retry_delay(error, attempt_number):
            """Exponential backoff, honoring Retry-After when available."""
            response = getattr(error, "resp", None)
            headers = getattr(response, "headers", {}) or {}
            retry_after = headers.get("retry-after") or headers.get("Retry-After")
            if retry_after:
                try:
                    return min(60.0, max(1.0, float(retry_after)))
                except (TypeError, ValueError):
                    pass
            return min(32.0, 2.0 ** attempt_number) + random.uniform(0.0, 1.0)
        async def calendar_call(
            function,
            *args,
            retryable=True,
            max_retries=4,
            **kwargs
        ):
            """Rate-limited Calendar call with retries for safe operations.
            Reads are safe to retry. Event creation explicitly disables
            automatic retries because a timed-out create may already have
            succeeded and a blind retry could create a duplicate.
            """
            attempt = 0
            while True:
                await calendar_limiter.acquire()
                try:
                    return await asyncio.to_thread(
                        lambda: function(*args, **kwargs)
                    )
                except Exception as error:
                    if (
                        not retryable
                        or not is_transient_google_error(error)
                        or attempt >= max_retries
                    ):
                        raise
                    attempt += 1
                    delay = retry_delay(error, attempt)
                    print(
                        f"[Calendar retry] {function.__name__} failed "
                        f"with HTTP {google_error_status(error)}; "
                        f"retry {attempt}/{max_retries} in {delay:.1f}s."
                    )
                    await asyncio.sleep(delay)
        def calendar_event_matches(event, desired_start, desired_end,
                                   desired_location, desired_description):
            """Confirm that the server-side event has all desired fields."""
            return (
                event.start == desired_start
                and event.end == desired_end
                and (event.location or "") == (desired_location or "")
                and (event.description or "") == (desired_description or "")
            )
        async def update_calendar_event_reliably(
            event_id,
            event_obj,
            desired_start,
            desired_end,
            desired_location,
            desired_description,
            max_attempts=5
        ):
            """Update an event, verify ambiguous outcomes, and retry safely.
            On a transient update error, re-fetch the event first. If Google
            applied the update but the response was lost, verification avoids
            sending the same update again. Otherwise the desired fields are
            reapplied to the latest event object and retried.
            """
            for attempt in range(1, max_attempts + 1):
                event_obj.start = desired_start
                event_obj.end = desired_end
                event_obj.location = desired_location
                event_obj.description = desired_description
                try:
                    await calendar_call(
                        gc.update_event,
                        event_obj,
                        retryable=False
                    )
                except Exception as update_error:
                    if not is_transient_google_error(update_error):
                        raise
                    print(
                        f"[Calendar update] Transient failure for "
                        f"{event_id} (attempt {attempt}/{max_attempts}): "
                        f"{update_error}"
                    )
                    # A 500/timeout can happen after the server committed
                    # the change. Read the event before deciding to retry.
                    try:
                        current_event = await calendar_call(
                            gc.get_event, event_id
                        )
                    except Exception as verify_error:
                        print(
                            f"[Calendar update] Could not verify "
                            f"{event_id} after the failed update: "
                            f"{verify_error}. Deferring this row to the "
                            "next scheduled sync rather than retrying with "
                            "a potentially stale event object."
                        )
                        return False
                    if calendar_event_matches(
                        current_event,
                        desired_start,
                        desired_end,
                        desired_location,
                        desired_description
                    ):
                        print(
                            f"[Calendar update] {event_id} was applied "
                            "despite the error response; verified."
                        )
                        return True
                    event_obj = current_event
                    if attempt >= max_attempts:
                        break
                    await asyncio.sleep(retry_delay(update_error, attempt))
                    continue
                # The API returned success. Confirm the stored event before
                # allowing the spreadsheet's sync markers to advance.
                try:
                    saved_event = await calendar_call(
                        gc.get_event, event_id
                    )
                except Exception as verify_error:
                    print(
                        f"[Calendar update] Update returned success for "
                        f"{event_id}, but verification failed: {verify_error}. "
                        "Deferring confirmation to the next scheduled sync."
                    )
                    return False
                if calendar_event_matches(
                    saved_event,
                    desired_start,
                    desired_end,
                    desired_location,
                    desired_description
                ):
                    return True
                print(
                    f"[Calendar update] Verification mismatch for "
                    f"{event_id} (attempt {attempt}/{max_attempts})."
                )
                event_obj = saved_event
                if attempt < max_attempts:
                    await asyncio.sleep(min(8.0, 2.0 ** attempt))
            return False
        # ============================================================
        # HELPER FUNCTIONS
        # ============================================================
        def get_value(row, column_index):
            if column_index >= len(row):
                return ""
            value = row[column_index]
            if value is None:
                return ""
            return str(value)
        def pad_row(row, length=22):
            result = list(row)
            while len(result) < length:
                result.append("")
            return result
        def get_delete_groups(rows_to_delete):
            """
            Groups consecutive original spreadsheet row numbers.
            Returns (starting_row, number_of_rows) in descending order.
            Example:
                [8, 9, 14, 21]
            Returns:
                [(21, 1), (14, 1), (8, 2)]
            """
            if not rows_to_delete:
                return []
            sorted_rows = sorted(
                set(rows_to_delete),
                reverse=True
            )
            groups = []
            group_start = sorted_rows[0]
            group_end = sorted_rows[0]
            for row_number in sorted_rows[1:]:
                if row_number == group_end - 1:
                    group_end = row_number
                else:
                    number_of_rows = (
                        group_start - group_end + 1
                    )
                    groups.append(
                        (group_end, number_of_rows)
                    )
                    group_start = row_number
                    group_end = row_number
            number_of_rows = (
                group_start - group_end + 1
            )
            groups.append(
                (group_end, number_of_rows)
            )
            return groups
        async def create_calendar_event(
            title,
            date,
            start_time,
            end_time,
            signups,
            description
        ):
            """
            Creates a Google Calendar event using a rate-limited
            worker-thread call.
            """
            if start_time.lower() != "all day":
                start_time = await utils.ZeropadDatetime(
                    "T", start_time
                )
                end_time = await utils.ZeropadDatetime(
                    "T", end_time
                )
                date = await utils.ZeropadDatetime(
                    "D", date
                )
                start = await utils.DateTimeCombine(
                    date, start_time
                )
                end = await utils.DateTimeCombine(
                    date, end_time
                )
            else:
                date = await utils.ZeropadDatetime(
                    "D", date
                )
                start = datetime.strptime(
                    date, "%m/%d/%Y"
                )
                end = datetime.strptime(
                    date, "%m/%d/%Y"
                )
            event = Event(
                title,
                start,
                end,
                location=signups,
                description=description
            )
            created_event = await calendar_call(
                gc.add_event,
                event,
                retryable=False
            )
            event_id = created_event.event_id
            print(
                f"Calendar event created: {title} ({event_id})"
            )
            return event_id
        # ============================================================
        # MAIN FUNCTION
        # ============================================================
        opencloud_client = None
        try:
            print("Starting Search...")
            nl = "\n"
            today = datetime.now().strftime("%m/%d/%Y")
            today_datetime = datetime.strptime(
                today, "%m/%d/%Y"
            )
            timecheck = await utils.TimeCheck(
                "12:00am", "12:15am"
            )
            if DEV_TOKEN != "False":
                timecheck = True
            if not timecheck:
                print("Timecheck is False")
                return
            # ========================================================
            # OPENCLOUD INITIALIZATION
            # ========================================================
            opencloud_client = httpx.AsyncClient(
                auth=(
                    OPEN_CLOUD_USERNAME,
                    OPEN_CLOUD_APP_TOKEN
                ),
                timeout=30.0
            )
            try:
                base_url = OPEN_CLOUD_WEBDAV_URL.rstrip("/")
                precheck = await opencloud_client.request(
                    "PROPFIND",
                    f"{base_url}/",
                    headers={"Depth": "0"}
                )
                if precheck.status_code in (401, 403):
                    try:
                        opencloud_client.auth = (
                            OPEN_CLOUD_USERNAME,
                            OPEN_CLOUD_APP_TOKEN
                        )
                    except RuntimeError as error:
                        print(
                            "[iterate_events] OpenCloud auth "
                            f"unavailable: {error}"
                        )
            except httpx.RequestError as error:
                print(
                    "[iterate_events] OpenCloud precheck failed: "
                    f"{error}"
                )
            # ========================================================
            # READ SCHEDULE ONCE
            # ========================================================
            print("Reading schedule snapshot...")
            schedule_rows = await sheets_read(
                wolfie_schedule.get_all_values,
                returnas="matrix",
                include_tailing_empty=False
            )
            if not schedule_rows:
                print("Schedule is empty.")
                return
            schedule_snapshot = [
                pad_row(row)
                for row in schedule_rows
            ]
            print(
                f"Loaded {len(schedule_snapshot)} schedule rows."
            )
            # Original row numbers are preserved throughout the run.
            rows_to_delete = []
            completed_sheet = None
            completed_next_row = None
            # ========================================================
            # NOTIFICATION INITIALIZATION
            # ========================================================
            unf_evt = discord.Embed(
                title="Unfilled Events Eligible for Assignment",
                description=today,
                url=(
                    "https://docs.google.com/spreadsheets/d/"
                    "1n_zqs13W4IsMAAvnX12I-sFmKtS6tfTpI4_8dnym58Q/"
                    "edit?usp=sharing"
                )
            )
            wk_unf_evts = ""
            wk_unf = 1
            unf = False
            # ========================================================
            # PROCESS SCHEDULE SNAPSHOT
            # ========================================================
            for index, original_row in enumerate(schedule_snapshot):
                x = index + 1
                row = pad_row(original_row)
                try:
                    # ------------------------------------------------
                    # END-OF-DATA CHECK
                    # ------------------------------------------------
                    current_a = get_value(row, 0)
                    next_a = ""
                    if index + 1 < len(schedule_snapshot):
                        next_a = get_value(
                            schedule_snapshot[index + 1], 0
                        )
                    if current_a == "" and next_a == "":
                        print(
                            f"Reached end of schedule at row {x}."
                        )
                        break
                    # ------------------------------------------------
                    # READ VALUES FROM SNAPSHOT
                    # ------------------------------------------------
                    date = get_value(row, 1).replace(" ", "")
                    try:
                        normalized_date = (
                            await utils.ZeropadDatetime(
                                "D", date
                            )
                        )
                        dtdate = datetime.strptime(
                            normalized_date, "%m/%d/%Y"
                        )
                    except (ValueError, TypeError, IndexError):
                        print(
                            f"Row {x}: Not a valid event date."
                        )
                        continue
                    title = get_value(row, 2)
                    location = get_value(row, 3)
                    stime = get_value(row, 4)
                    etime = get_value(row, 5)
                    event_type = get_value(row, 6)
                    wolfie = get_value(row, 8)
                    spotter = get_value(row, 9)
                    requestor = get_value(row, 10)
                    confirmed = get_value(row, 12)
                    additional_info = get_value(row, 13)
                    cal_created = get_value(row, 15)
                    old_date = get_value(row, 16)
                    old_start_time = get_value(row, 17)
                    old_wolfie = get_value(row, 18)
                    old_spotter = get_value(row, 19)
                    old_additional_info = get_value(row, 20)
                    old_confirmed = get_value(row, 21)
                    start_time = str(
                        await utils.Convert24h(stime)
                    )
                    end_time = str(
                        await utils.Convert24h(etime)
                    )
                    # ------------------------------------------------
                    # BUILD SIGNUPS STRING
                    # ------------------------------------------------
                    signups_list = (
                        wolfie + " " + spotter
                    ).replace(nl, " ").split(" ")
                    signups_list = [
                        value
                        for value in signups_list
                        if value
                    ]
                    signups = ""
                    for signup_index, signup in enumerate(
                        signups_list
                    ):
                        if signup_index % 2 == 0:
                            signups += signup + " "
                        elif signup_index != len(signups_list) - 1:
                            signups += signup + ", "
                        else:
                            signups += signup
                    signups = signups.strip()
                    print(
                        f"Processing row {x}: {title}"
                    )
                    # ------------------------------------------------
                    # CONFIRMATION STATUS
                    # ------------------------------------------------
                    if confirmed == "--":
                        confirm = "Yes"
                    elif confirmed == "":
                        confirm = "No"
                    elif confirmed == "x":
                        confirm = "No"
                    elif "/" in confirmed:
                        confirm = "Yes"
                    else:
                        confirm = "No"
                    description = (
                        f"Location: {location}{nl}{nl}"
                        f"Requestor: {requestor}{nl}{nl}"
                        f"Event is Confirmed: {confirm}{nl}{nl}"
                        f"Additional Notes: {additional_info}"
                    )
                    # =================================================
                    # FUTURE EVENTS
                    # =================================================
                    if dtdate >= today_datetime:
                        # --------------------------------------------
                        # NEW CALENDAR EVENT
                        # --------------------------------------------
                        if cal_created.strip() == "":
                            evt_str = await create_calendar_event(
                                title,
                                date,
                                start_time,
                                end_time,
                                signups,
                                description
                            )
                            embed = discord.Embed(
                                title=title,
                                description=f"Location: {location}",
                                url=(
                                    "https://docs.google.com/spreadsheets/d/"
                                    "1n_zqs13W4IsMAAvnX12I-sFmKtS6tfTpI4_8dnym58Q/"
                                    "edit?usp=sharing"
                                )
                            )
                            embed.add_field(
                                name="Event Date:",
                                value=date
                            )
                            embed.add_field(
                                name="Event Duration:",
                                value=f"{start_time}-{end_time}"
                            )
                            embed.add_field(
                                name="Requestor Contact:",
                                value=requestor,
                                inline=False
                            )
                            if additional_info != "":
                                embed.add_field(
                                    name="Additional Info:",
                                    value=additional_info,
                                    inline=False
                                )
                            embed.set_footer(
                                text=(
                                    "Info subject to change. Acts as event "
                                    "creation receipt. Check spreadsheet "
                                    "for accurate info."
                                )
                            )
                            sheetchan = bot.get_channel(
                                902627884995321937
                            )
                            await sheetchan.send(embed=embed)
                            # P:V is one contiguous range.
                            new_tracking_values = [
                                evt_str,
                                date,
                                start_time,
                                wolfie,
                                spotter,
                                additional_info,
                                confirmed
                            ]
                            await sheets_write(
                                wolfie_schedule.update_values,
                                f"P{x}:V{x}",
                                [new_tracking_values]
                            )
                            row[15:22] = new_tracking_values
                        # --------------------------------------------
                        # EXISTING CALENDAR EVENT
                        # --------------------------------------------
                        elif current_a != "":
                            event_id = cal_created
                            edevt = None
                            try:
                                edevt = await calendar_call(
                                    gc.get_event,
                                    event_id
                                )
                            except Exception as lookup_error:
                                print(
                                    f"Row {x}: Calendar ID lookup "
                                    f"failed: {lookup_error}"
                                )
                                # Fallback: search by date and title.
                                try:
                                    lookup_date = datetime.strptime(
                                        normalized_date,
                                        "%m/%d/%Y"
                                    )
                                    def find_matching_events():
                                        return list(
                                            gc.get_events(
                                                lookup_date - timedelta(days=1),
                                                lookup_date + timedelta(days=1),
                                                query=title,
                                                timezone="America/New_York"
                                            )
                                        )
                                    matching_events = await calendar_call(
                                        find_matching_events
                                    )
                                    if matching_events:
                                        edevt = matching_events[0]
                                        event_id = edevt.event_id
                                    else:
                                        print(
                                            f"Row {x}: No matching "
                                            "Calendar event found."
                                        )
                                        await sheets_write(
                                            wolfie_schedule.update_value,
                                            f"P{x}",
                                            ""
                                        )
                                        row[15] = ""
                                        continue
                                except Exception as fallback_error:
                                    print(
                                        f"Row {x}: Calendar fallback "
                                        f"failed: {fallback_error}"
                                    )
                                    await sheets_write(
                                        wolfie_schedule.update_value,
                                        f"P{x}",
                                        ""
                                    )
                                    row[15] = ""
                                    continue
                            # ----------------------------------------
                            # COMPARE STORED TRACKING VALUES
                            # ----------------------------------------
                            datechk = old_date == date
                            startchk = old_start_time == start_time
                            wolfchk = old_wolfie == wolfie
                            spotchk = old_spotter == spotter
                            addchk = old_additional_info == additional_info
                            confchk = old_confirmed == confirmed
                            new_description = (
                                f"Location: {location}{nl}{nl}"
                                f"Requestor: {requestor}{nl}{nl}"
                                f"Event is Confirmed: {confirm}{nl}{nl}"
                                f"Additional Notes: {additional_info}"
                            )
                            edited = False
                            # ----------------------------------------
                            # DATE / TIME
                            # ----------------------------------------
                            desired_start = await utils.DateTimeCombine(
                                date, start_time
                            )
                            desired_end = await utils.DateTimeCombine(
                                date, end_time
                            )
                            if (
                                not datechk
                                or not startchk
                                or edevt.start != desired_start
                                or edevt.end != desired_end
                            ):
                                edevt.start = desired_start
                                edevt.end = desired_end
                                edited = True
                            # ----------------------------------------
                            # LOCATION / SIGNUPS
                            # ----------------------------------------
                            if edevt.location != signups:
                                edevt.location = signups
                                edited = True
                            # ----------------------------------------
                            # DESCRIPTION
                            # ----------------------------------------
                            if edevt.description != new_description:
                                edevt.description = new_description
                                edited = True
                            # ----------------------------------------
                            # UPDATE CALENDAR ONCE
                            # ----------------------------------------
                            calendar_sync_success = True
                            if edited:
                                try:
                                    calendar_sync_success = (
                                        await update_calendar_event_reliably(
                                            event_id,
                                            edevt,
                                            desired_start,
                                            desired_end,
                                            signups,
                                            new_description
                                        )
                                    )
                                    if calendar_sync_success:
                                        print(
                                            f"Row {x}: Calendar event "
                                            "updated and verified."
                                        )
                                    else:
                                        print(
                                            f"Row {x}: Calendar update "
                                            "remains pending after retries; "
                                            "tracking cells were not advanced."
                                        )
                                except Exception as update_error:
                                    calendar_sync_success = False
                                    print(
                                        f"Row {x}: Calendar update failed "
                                        f"permanently: {update_error}. "
                                        "Tracking cells were not advanced."
                                    )
                            # ----------------------------------------
                            # UPDATE TRACKING CELLS ONLY AFTER SYNC
                            # ----------------------------------------
                            new_tracking_values = [
                                event_id,
                                date,
                                start_time,
                                wolfie,
                                spotter,
                                additional_info,
                                confirmed
                            ]
                            old_tracking_values = [
                                cal_created,
                                old_date,
                                old_start_time,
                                old_wolfie,
                                old_spotter,
                                old_additional_info,
                                old_confirmed
                            ]
                            if (
                                calendar_sync_success
                                and new_tracking_values != old_tracking_values
                            ):
                                await sheets_write(
                                    wolfie_schedule.update_values,
                                    f"P{x}:V{x}",
                                    [new_tracking_values]
                                )
                                row[15:22] = new_tracking_values
                            # ----------------------------------------
                            # UNFILLED EVENTS: NEXT 7 DAYS
                            # ----------------------------------------
                            if (
                                dtdate
                                <= datetime.now() + timedelta(days=7)
                            ):
                                desc = (
                                    f"{date}: "
                                    f"{start_time}-{end_time}"
                                )
                                if wolfie == "" and spotter == "":
                                    unf_evt.add_field(
                                        name=f"{title} - W & S Required",
                                        value=desc,
                                        inline=False
                                    )
                                elif wolfie == "":
                                    unf_evt.add_field(
                                        name=f"{title} - Wolfie Required",
                                        value=desc,
                                        inline=False
                                    )
                                elif spotter == "":
                                    unf_evt.add_field(
                                        name=f"{title} - Spotter Required",
                                        value=desc,
                                        inline=False
                                    )
                                if wolfie == "" or spotter == "":
                                    unf = True
                            # ----------------------------------------
                            # WEEKLY UNFILLED EVENTS
                            # ----------------------------------------
                            weekday = datetime.today().weekday()
                            if (
                                weekday == 6
                                and dtdate
                                <= datetime.now() + timedelta(days=15)
                                and (wolfie == "" or spotter == "")
                            ):
                                weekday_names = {
                                    0: "Mo",
                                    1: "Tu",
                                    2: "We",
                                    3: "Th",
                                    4: "Fr",
                                    5: "Sa",
                                    6: "Su"
                                }
                                wkday = weekday_names[dtdate.weekday()]
                                truncdat = dtdate.strftime("%m/%d")
                                sstime = stime.lower().replace(" ", "")
                                eetime = etime.lower().replace(" ", "")
                                if len(sstime) < 7:
                                    sstime = "0" + sstime
                                if len(eetime) < 7:
                                    eetime = "0" + eetime
                                evt = (
                                    f"{wk_unf}. {wkday} {truncdat} "
                                    f"@ {sstime} - {eetime} "
                                )
                                if wolfie == "" and spotter == "":
                                    evt += "(1x W, 1x S)"
                                elif wolfie == "":
                                    evt += "(1x W)"
                                elif spotter == "":
                                    evt += "(1x S)"
                                wk_unf_evts += evt + nl
                                wk_unf += 1
                        # --------------------------------------------
                        # TOMORROW: PHOTO FOLDER
                        # --------------------------------------------
                        if (
                            today_datetime + timedelta(days=1)
                            == dtdate
                        ):
                            description_lower = additional_info.lower()
                            event_type_lower = event_type.lower()
                            # Preserve the original cancellation
                            # field behavior from the source function.
                            is_cancelled = wolfie.lower()
                            if (
                                "cancelled" in is_cancelled
                                or "no coverage" in is_cancelled
                            ):
                                evt_type = "none"
                            elif (
                                "off campus" in description_lower
                                or "off-campus" in description_lower
                            ):
                                evt_type = "off_campus"
                            elif (
                                "bb" in event_type_lower
                                or "football" in event_type_lower
                                or "senior night" in event_type_lower
                            ):
                                evt_type = "sports_event"
                            elif (
                                "meeting" in event_type_lower
                                or "tournament" in event_type_lower
                                or "uca" in event_type_lower
                                or "rehersal" in event_type_lower
                                or "practice" in event_type_lower
                            ):
                                evt_type = "none"
                            else:
                                evt_type = "on_campus"
                            event_date = dtdate.strftime(
                                "%Y/%m/%d"
                            )
                            if evt_type != "none":
                                try:
                                    await utils.createEventFolder(
                                        title,
                                        event_date,
                                        evt_type,
                                        spotter,
                                        client=opencloud_client
                                    )
                                except Exception:
                                    await utils.ErrorHandler(
                                        Exception,
                                        (
                                            "createEventFolder "
                                            f"(event: {title}, row: {x})"
                                        )
                                    )
                    # =================================================
                    # COMPLETED EVENTS
                    # =================================================
                    elif dtdate < today_datetime:
                        # --------------------------------------------
                        # GET COMPLETED WORKSHEET
                        # --------------------------------------------
                        if completed_sheet is None:
                            academic_year = (
                                await utils.GetAcademicYear()
                            )
                            completed_sheet = (
                                gsheet.worksheet_by_title(
                                    f"COMPLETED {academic_year} EVENTS"
                                )
                            )
                            completed_next_row = int(
                                await sheets_read(
                                    lambda: completed_sheet.cell(
                                        "AD1"
                                    ).value
                                )
                            )
                        destination_row = completed_next_row
                        # --------------------------------------------
                        # COPY SOURCE DATA
                        # --------------------------------------------
                        # A:G and I:O are copied separately to avoid
                        # overwriting column H.
                        first_seven_columns = [
                            get_value(row, i)
                            for i in range(0, 7)
                        ]
                        last_seven_columns = [
                            get_value(row, i)
                            for i in range(8, 15)
                        ]
                        await sheets_write(
                            completed_sheet.update_values,
                            f"A{destination_row}:G{destination_row}",
                            [first_seven_columns]
                        )
                        await sheets_write(
                            completed_sheet.update_values,
                            f"I{destination_row}:O{destination_row}",
                            [last_seven_columns]
                        )
                        print(
                            f"Row {x}: Copied to completed events "
                            f"row {destination_row}."
                        )
                        # No requester emails or email-related
                        # Discord notifications are generated.
                        # Queue source row for deletion after all
                        # snapshot rows have been processed.
                        rows_to_delete.append(x)
                        completed_next_row += 1
                except Exception:
                    await utils.ErrorHandler(
                        Exception,
                        f"iterate_events (row {x})"
                    )
                    # Leave failed rows in SCHEDULE.
                    # They will be retried on the next run.
            # ========================================================
            # DELETE COMPLETED ROWS
            # ========================================================
            if rows_to_delete:
                print(
                    "Completed rows queued for deletion: "
                    f"{sorted(rows_to_delete)}"
                )
                delete_groups = get_delete_groups(
                    rows_to_delete
                )
                for start_row, number_of_rows in delete_groups:
                    print(
                        f"Deleting {number_of_rows} row(s) "
                        f"starting at row {start_row}."
                    )
                    await sheets_write(
                        wolfie_schedule.delete_rows,
                        start_row,
                        number_of_rows
                    )
                print(
                    f"Deleted {len(rows_to_delete)} completed "
                    "schedule rows."
                )
            # ========================================================
            # SEND UNFILLED EVENT NOTIFICATIONS
            # ========================================================
            chan = bot.get_channel(
                902627543864205342
            )
            chan2 = bot.get_channel(
                1074749682414272652
            )
            if unf:
                await chan2.send(embed=unf_evt)
            if wk_unf > 1:
                wk_unf_embd = discord.Embed(
                    title="Unfilled Events In The Coming Two Weeks",
                    description=f"```{wk_unf_evts}```",
                    url=(
                        "https://docs.google.com/spreadsheets/d/"
                        "1n_zqs13W4IsMAAvnX12I-sFmKtS6tfTpI4_8dnym58Q/"
                        "edit?usp=sharing"
                    )
                )
                await chan2.send(embed=wk_unf_embd)
            await chan.send(
                "Event calendar is now up-to-date!"
            )
            print("Search Completed")
        except Exception:
            await utils.ErrorHandler(
                Exception,
                "Main Loop (iterate_events)"
            )
        finally:
            if opencloud_client is not None:
                try:
                    await opencloud_client.aclose()
                except Exception as close_error:
                    print(
                        "OpenCloud client close failed: "
                        f"{close_error}"
                    )

    
    @tasks.loop(minutes=15)
    async def timeoff():
        try:
            print("Checking Time Off")
            nl = '\n'
            chan = bot.get_channel(1074749595931906100)
            today = datetime.now().strftime("%m/%d/%Y")
            timecheck = await utils.TimeCheck('4:00am','4:15am')
            #timecheck = True
            if timecheck == True:
                x = 1; y = True
                x= int(PTOlist.cell(f"J1").value)
                while y == True:
                    pause = 2
                    x += 1
                    print(x)
                    name = str(PTOlist.cell(f"A{x}").value)
                    evtchk = str(PTOlist.cell(f"G{x}").value)
                    if name == "": break
                    elif evtchk != "": pass
                    elif evtchk == "": # Runs if there is no event created and a name
                        pause += 5
                        start_date = str(PTOlist.cell(f"B{x}").value)
                        end_date = str(PTOlist.cell(f"D{x}").value)
                        description = str(PTOlist.cell(f"F{x}").value)
                        try:
                            start_time = await utils.Convert24h(str(PTOlist.cell(f"C{x}").value))
                        except:
                            start_time = "All Day"
                        try:
                            end_time = await utils.Convert24h(str(PTOlist.cell(f"E{x}").value))
                        except:
                            end_time = "All Day"
                        await gcal.create_event(f"Time Off - {name}",start_date,start_time,end_time,"",description,end_date,"pto")
                        print(f"{name} has time-off added to calendar")
                        PTOlist.update_value(f"G{x}","X")
                        embed=discord.Embed(title=f'Time Off Request: {name}', color=0x00ff00)
                        embed.add_field(name="Start Date/Time:", value=f"{start_date} - {start_time}", inline=False)
                        embed.add_field(name="End Date/Time:", value=f"{end_date} - {end_time}", inline=False)
                        embed.add_field(name="Reason For Time Off:",value=description,inline=False)
                        await chan.send(embed=embed)
                    print(f"{pause}s pause")
                    await asyncio.sleep(pause)
                print("All New PTO Updated")
                chan2 = bot.get_channel(902627543864205342)
                await chan2.send("PTO calendar is now up-to-date!")
            else: print("Timecheck False")
        except Exception: await utils.ErrorHandler(Exception,"Time Off Calendar")

class management_utils:
    @tasks.loop(minutes=15)
    async def weekly_email():
        pass

    @tasks.loop(minutes=15)
    async def unfilled_events(wolfie="",spotter="",lst=[],finished=False):
        pass


class discord_cmds:
    @bot.command(pass_context=True)
    async def hyperlink(ctx, link, text):
        embed=discord.Embed(title=text,url=link)
        await ctx.send(embed=embed)

async def main():
    print("This is for testing only! Beginning Testing...")
    #await WolfieAutomation.LookForNewEmails()
    #await WolfieAutomation.WeeklyEventEmail()
    #await WolfieAutomation.EmailConfirmation()
    #await utils.GetEmailList()
    #await WolfieAutomation.DailyCheck()
    #await WolfieAutomation.Check4Requests()
    #await gcal.create_event("test","11/10/2022","12:00","14:00","James Boglioli, Maddie Smyth","test")
    #await utils.GetAcademicYear()
    #await utils.AutoUpdate()
    print("Testing has finished")

#try:
#    service = gmail.authenticate()
#except:
#    print("Failed to authenticate!")


bot.run(TOKEN)

# What the bot needs to do:
#
# (3) Use responded emails to confirm the event with the requester
# (5) Accept WOLFIE APPLICATIONS and begin preliminary processing from inbox
# (6) Allow TEXT confirmation and signup
# (8) Give users signed up for the same event contact info for eachother in the confirmation email
#
# (8) Allow event confirmation/notification/etc to be done via Discord
#
# Email title for confirmation emails: f"CONFIRM WOLFIE SHIFT -- {shift_date} -- {event_name}"
# Email body for confirmmation emails: f"Event: {event_title}{nl}Event Location: {event_location}{nl}Event Time: {event_time}{nl}{nl}Assigned Wolfie: {a_wolfie}{nl}Assigned Spotter: {a_spotter}{nl}{nl}Please respond 'YES' to this email to confirm your shift, or 'NO' to cancel"
#
# Email title for weekly emails: f"WOLFIE EVENTS -- {monday_date} - {sunday_date}"
# 


# WHAT THE BOT CURRENTLY DOES:
# (1) Sends out emails every week (Friday) listing every event, and asking people to sign up
#       - Uses the wolfie contact information to gather email list
#       - Allows responses to email that signs the user up for a slot on the event
#       - Sends confirmation email to signup email giving user basic info about the shift
#           - Puts name of respondant into the spreadsheet
#
# (2) Sends out confirmation emails for shifts 3 days prior to the shift to confirm availability and remind staff
#       - Accepts response emails confirming availability
#           - Fills out confirmation on the spreadsheet (for potential use emailing requestor for confirmation)
#           - Gives a list of all the names of people working the shift wih you, so you can communicate about the shift
#
# (3) Processes appearance request forms
#       - Fills out spreadsheet with formatted information
#       - Emails management email list confirming processing
#       - sends out a new-shift alert for shifts that are before the next Friday email
#           - allows responses to sign up for the shift
#       - detects if a shift has too quick of a turnaround to fill
#           - alerts management
#           - does not add the event to the spreadsheet

#OLD CLASSES
class gmail:
    def authenticate():
        creds = None
        # the file token.pickle stores the user's access and refresh tokens, and is
        # created automatically when the authorization flow completes for the first time
        if os.path.exists("token.pickle"):
            with open("token.pickle", "rb") as token:
                creds = pickle.load(token)
        # if there are no (valid) credentials availablle, let the user log in.
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            # save the credentials for the next run
            with open("token.pickle", "wb") as token:
                pickle.dump(creds, token)
        return build('gmail', 'v1', credentials=creds)

    def add_attachment(message, filename):
        content_type, encoding = guess_mime_type(filename)
        if content_type is None or encoding is not None:
            content_type = 'application/octet-stream'
        main_type, sub_type = content_type.split('/', 1)
        if main_type == 'text':
            fp = open(filename, 'rb')
            msg = MIMEText(fp.read().decode(), _subtype=sub_type)
            fp.close()
        elif main_type == 'image':
            fp = open(filename, 'rb')
            msg = MIMEImage(fp.read(), _subtype=sub_type)
            fp.close()
        elif main_type == 'audio':
            fp = open(filename, 'rb')
            msg = MIMEAudio(fp.read(), _subtype=sub_type)
            fp.close()
        else:
            fp = open(filename, 'rb')
            msg = MIMEBase(main_type, sub_type)
            msg.set_payload(fp.read())
            fp.close()
        filename = os.path.basename(filename)
        msg.add_header('Content-Disposition', 'attachment', filename=filename)
        message.attach(msg)

    def send(service, destination, obj, body, attachments=[]):
        return service.users().messages().send(
          userId="me",
          body=gmail.build_message(destination, obj, body, attachments)
        ).execute()

    def build_message(destination, obj, body, attachments=[]):
        if not attachments: # no attachments given
            message = MIMEText(body)
            message['bcc'] = destination
            message['from'] = our_email
            message['subject'] = obj
        else:
            message = MIMEMultipart()
            message['bcc'] = destination
            message['from'] = our_email
            message['subject'] = obj
            message.attach(MIMEText(body))
            for filename in attachments:
                gmail.add_attachment(message, filename)
        return {'raw': urlsafe_b64encode(message.as_bytes()).decode()}

    def search_messages(service, query, tags = ""):
        if tags != "": query = tags + " " + query
        result = service.users().messages().list(userId='me',q=query).execute()
        messages = [ ]
        if 'messages' in result:
            messages.extend(result['messages'])
        while 'nextPageToken' in result:
            page_token = result['nextPageToken']
            result = service.users().messages().list(userId='me',q=query, pageToken=page_token).execute()
            if 'messages' in result:
                messages.extend(result['messages'])
        return messages

    def get_size_format(b, factor=1024, suffix="B"):
        """
        Scale bytes to its proper byte format
        e.g:
            1253656 => '1.20MB'
            1253656678 => '1.17GB'
        """
        for unit in ["", "K", "M", "G", "T", "P", "E", "Z"]:
            if b < factor:
                return f"{b:.2f}{unit}{suffix}"
            b /= factor
        return f"{b:.2f}Y{suffix}"

    def clean(text):
        # clean text for creating a folder
        return "".join(c if c.isalnum() else "_" for c in text)

    def parse_parts(service, parts, folder_name, message):
        """
        Utility function that parses the content of an email partition
        """
        if parts:
            for part in parts:
                filename = part.get("filename")
                mimeType = part.get("mimeType")
                body = part.get("body")
                data = body.get("data")
                file_size = body.get("size")
                part_headers = part.get("headers")
                if part.get("parts"):
                    # recursively call this function when we see that a part
                    # has parts inside
                    gmail.parse_parts(service, part.get("parts"), folder_name, message)
                if mimeType == "text/plain":
                    # if the email part is text plain
                    if data:
                        text = urlsafe_b64decode(data).decode()
                        print(text)
                        body_dict["body"] = text
                        return text
                elif mimeType == "text/html":
                    # if the email part is an HTML content
                    # save the HTML file and optionally open it in the browser
                    if not filename:
                        filename = "index.html"
                    filepath = os.path.join(folder_name, filename)
                    print("Saving HTML to", filepath)
                else:
                    # attachment other than a plain text or HTML
                    for part_header in part_headers:
                        part_header_name = part_header.get("name")
                        part_header_value = part_header.get("value")
                        if part_header_name == "Content-Disposition":
                            if "attachment" in part_header_value:
                                # we get the attachment ID 
                                # and make another request to get the attachment itself
                                print("Saving the file:", filename, "size:", gmail.get_size_format(file_size))
                                attachment_id = body.get("attachmentId")
                                attachment = service.users().messages() \
                                            .attachments().get(id=attachment_id, userId='me', messageId=message['id']).execute()
                                data = attachment.get("data")
                                filepath = os.path.join(folder_name, filename)
                                if data:
                                    pass

    def read_message(service, message):
        """
        This function takes Gmail API `service` and the given `message_id` and does the following:
            - Downloads the content of the email
            - Prints email basic information (To, From, Subject & Date) and plain/text parts
            - Creates a folder for each email based on the subject
            - Downloads text/html content (if available) and saves it under the folder created as index.html
            - Downloads any file that is attached to the email and saves it in the folder created
        """
        msg = service.users().messages().get(userId='me', id=message['id'], format='full').execute()
        # parts can be the message body, or attachments
        payload = msg['payload']
        headers = payload.get("headers")
        parts = payload.get("parts")
        folder_name = "email"
        has_subject = False
        l = {"to":"","from":"","date":"","subject":"","body":""}
        if headers:
            # this section prints email basic info & creates a folder for the email
            for header in headers:
                name = header.get("name")
                value = header.get("value")
                if name.lower() == 'from':
                    # we print the From address
                    print("From:", value)
                    l["from"] = value
                if name.lower() == "to":
                    # we print the To address
                    print("To:", value)
                    l["to"] = value
                if name.lower() == "subject":
                    # make our boolean True, the email has "subject"
                    has_subject = True
                    # make a directory with the name of the subject
                    folder_name = gmail.clean(value)
                    print("Subject:", value)
                    l["subject"] = value
                if name.lower() == "date":
                    # we print the date when the message was sent
                    print("Date:", value)
                    l["date"] = value
        if not has_subject:
            # if the email does not have a subject, then make a folder with "email" name
            # since folders are created based on subjects
            if not os.path.isdir(folder_name):
                os.mkdir(folder_name)
        value = gmail.parse_parts(service, parts, folder_name, message)
        l["body"] = value
        if l["body"] == None:
            l["body"] = body_dict["body"]
        print("="*50)
        print(l)
        return l

    def mark_as_read(service, query):
        messages_to_mark = gmail.search_messages(service, query, "in:unread")
        return service.users().messages().batchModify(
        userId='me',
        body={
              'ids': [ msg['id'] for msg in messages_to_mark ],
              'removeLabelIds': ['UNREAD']
        }
        ).execute()

    def mark_as_unread(service, query):
        messages_to_mark = gmail.search_messages(service, query)
        # add the label UNREAD to each of the search results
        return service.users().messages().batchModify(
            userId='me',
            body={
                'ids': [ msg['id'] for msg in messages_to_mark ],
                'addLabelIds': ['UNREAD']
            }
        ).execute()

    def delete_messages(service, query):
        messages_to_delete = gmail.search_messages(service, query)
        # it's possible to delete a single message with the delete API, like this:
        # service.users().messages().delete(userId='me', id=msg['id'])
        # but it's also possible to delete all the selected messages with one query, batchDelete
        return service.users().messages().batchDelete(
        userId='me',
        body={
              'ids': [ msg['id'] for msg in messages_to_delete]
        }
        ).execute()

class WolfieAutomation:
    #@tasks.loop(minutes=2)
    async def LookForNewEmails():                                               # checks to see if there are any unread emails
        try:
            m = gmail.search_messages(service,"","in:unread")
        except:
            m = []
        if len(m) > 0:
            await WolfieAutomation.Check4Requests()
            await WolfieAutomation.EmailConfirmation()
            print("EMAIL SEARCH FINISHED")
            try: gmail.mark_as_read(service, "in:unread")
            except: pass

    #@tasks.loop(minutes=60)
    async def WeeklyEventEmail():                                               # Sends out email Friday Morning listing all the shifts for the next week
        # check sheet for all events that are occuring between monday and sunday
        # send out a list of weekly events that you can sign up for
        # include empty and full positions listed
        nl = '\n'
        timecheck = await utils.TimeCheck('8:00am','9:00am',4)
        if timecheck == True:
            week_events.clear()
            weekapi.delete_cols(2,4)
            weekapi.insert_cols(2,4)
            today = datetime.today() + timedelta(days=3)
            startdate = today.strftime(f"%{monthvar}m/%d")
            sunday = today + timedelta(days=6)
            enddate = sunday.strftime(f"%{monthvar}m/%d")
            print(f"{startdate} || {enddate}")
            weekapi.update_value('A2',startdate)
            weekapi.update_value('A4',enddate)
            day = startdate; dayx = today
            x = 0
            dates = []
            while x < 7:
                print(day)
                dates = dates + pygsheets.Worksheet.find(wolfie_schedule,f'{day}',cols = (1,2),matchEntireCell=True)
                dayx = dayx + timedelta(days=1); day = dayx.strftime(f"%{monthvar}m/%d")
                x += 1
            x = 1
            for cell in dates:
                slots = 0
                date = cell.value
                row = cell.row
                time = wolfie_schedule.cell(f"E{row}").value
                location = wolfie_schedule.cell(f"D{row}").value
                name = wolfie_schedule.cell(f"C{row}").value
                weekapi.update_value(f'B{x}',date)
                weekapi.update_value(f'C{x}',time)
                weekapi.update_value(f'D{x}',location)
                weekapi.update_value(f'E{x}',name)
                if wolfie_schedule.cell(f"I{row}").value == "": slots += 1
                wolfies = wolfie_schedule.cell(f"H{row}").value
                if wolfies == "": slots += int(wolfie_schedule.cell(f"G{row}").value)
                else:
                    wolfies = wolfies.split(",")
                    slots += int(wolfie_schedule.cell(f"G{row}").value) - len(wolfies)
                week_events[x] = [slots, date, time, name, location]
                x += 1
            print(week_events)
            body = ""
            y = week_events
            z = 1
            while z < x:
                body = body + nl + f"{z}: ({y[z][0]}ppl) - {y[z][1]} {y[z][2]} - {y[z][3]} [{y[z][4]}"[:60] + "]"
                z += 1
            body = f'The Following events need to be filled this week:{nl}{nl}' + body + nl + nl + f'Respond to this email with the event number you wish to take{nl}(EMAIL SHOULD ONLY CONTAIN EVENT NUMBER)'
            print(body)
            gmail.send(service, f"{await utils.GetEmailList()}" ,f"WOLFIE EVENTS -- {startdate} - {enddate}",body)

    #@tasks.loop(minutes=60)
    async def DailyCheck():                                                     # Sends out email asking you to confirm your shift availability
        # check for events on calendar day (2 days in advance)
        # send out emails to check for confirmation of the signed up users
        nl = "\n"
        timecheck = await utils.TimeCheck('8:30am','9:30am')
        if timecheck == True:
            today = datetime.today() + timedelta(days=event_confirmation_days)
            eventdate = today.strftime(f"#{monthvar}m/%d")
            dates = pygsheets.Worksheet.find(wolfie_schedule,f'{eventdate}',cols = (1,2),matchEntireCell=True)
            x = 5
            value = "1"
            email_list = {}
            while value != "":
                value = contact_info.cell(f"F{x}").value
                worker_name = contact_info.cell(f"A{x}").value.replace(" ","")
                email_list[worker_name.lower()] = value.lower()
                x += 1
                value = contact_info.cell(f"F{x}").value
            print(email_list)
            for x in dates:
                emails = []
                row = x.row
                wolfies = wolfie_schedule.cell(f"H{row}").value; spotters = wolfie_schedule.cell(f"I{row}").value
                event_name = wolfie_schedule.cell(f"C{row}").value
                names = wolfies + ", " + spotters
                names = names.replace(" ","").split(",")
                for name in names:
                    try:
                        email = email_list[name.lower()]
                        print(email)
                        emails.append(email)
                    except KeyError:
                        print("Not in Contact Info")
                    except:
                        print("Position not filled")
                emails = str(emails).replace("[","").replace("]","").replace("'","").replace('"',"")
                body = f"To confirm your shift, reply to this email! (Any response works) {nl}{nl}All the people working your shift are: {names}{nl}{nl}More information about your shift can be found on the Wolfie scheduling spreadsheet. {nl}{nl}If you have a change in availability or can't work this shift, please reach out to {Marketing_Director} and {Project_Maintainer} ASAP!"
                gmail.send(service, emails, f"CONFIRM WOLFIE SHIFT -- {eventdate} -- {event_name}",body)

    #@tasks.loop(minutes=60)
    async def Check4Application():
        # check inbox for any application emails
        # send a preliminary email asking basic questions, CCing Maria and James
        pass

    async def Check4Requests():                                                 # Checks for Appearance Request Forms
        # check inbox for any email with title "WOLFIE APPEARANCE REQUEST FORM"
        # turn all request emails into a dict containing all the required boxes to fill on sheet
        # post the request to the sheet
        # send out an email blast notifying wolfies that they can sign up
        # allow signup by replying to the email?
        # make sure email is after end date of the last weekly email that was sent
        nl = '\n'
        try:
            m = gmail.search_messages(service, "subject:WOLFIE APPEARANCE REQUEST FORM Submission", "in:unread in:inbox")
        except:
            m = []
        for msg in m:
            msg_dict = gmail.read_message(service, msg)
            body = msg_dict["body"].split("*NOTE: DO NOT REPLY * to this email as the address that it is sent from")[-1]
            print("+------------------------+")
            body = body.split(nl)
            requestform = []
            form_headers = ["Organization ", "Contact Name ","Address ","City ","State ","Zip ","Phone # ","Phone (Cell) ","Email ","Event Title ","Description ","Role of mascot at event ","Date of event","Time of requested appearance","Location","Driving Directions"]
            for x in body:
                try:
                    if x.split()[0] == ">":
                        x = x.replace("\r","").replace("> ","")
                        for y in form_headers:
                            if x.startswith(y):
                                requestform.append(x)
                                print(x)
                                break
                except: pass
            print(requestform)
            reqdate = requestform[12].replace("Date of event ","").split("/")
            print(reqdate)
            day = reqdate[1]
            month = reqdate[2]
            reqdate = reqdate[0] + "/" + reqdate[1]
            print(reqdate)
            cellorder = [
                await utils.wkday(reqdate),
                reqdate,
                requestform[9].replace("Event Title ",""),
                requestform[14].replace("Location ",""),
                requestform[13].replace("Time of requested appearance ",""),
                requestform[11].replace("Role of mascot at event ",""),
                1, "", "",
                requestform[1].replace("Contact Name ",""),
                requestform[8].replace("Email ",""),
                (requestform[6].replace("Phone #","") + nl + requestform[7].replace("Phone (Cell)","")).replace(" ",""),
                datetime.today().strftime(f"#{monthvar}m/%d"),
            ]
            print("--------------------------------------")
            val = (datetime.strptime(reqdate, "%m/%d") - timedelta(days=1)).strftime(f"#{monthvar}m/%d")
            while True:
                print(val)
                try:
                    eventb4cell = pygsheets.Worksheet.find(wolfie_schedule,val,cols=(2,2),matchEntireCell=True)[-1]
                    break
                except:
                    val = (datetime.strptime(val, "%m/%d") - timedelta(days=1)).strftime(f"#{monthvar}m/%d")
            eventdate = await utils.GetDate(reqdate)
            earliestdate = await utils.GetDate(weekapi.cell("A4").value)
            wolfie_schedule.insert_rows(eventb4cell.row,1)
            row = eventb4cell.row + 1
            a = 1
            for x in cellorder:
                wolfie_schedule.update_value((row,a),x)
                a += 1
            today = datetime.strptime(datetime.today().strftime("%b %d %Y"), "%b %d %Y")
            if eventdate > earliestdate or eventdate - today > timedelta(days=event_confirmation_days):
                if eventdate > earliestdate:
                    gmail.send(service, Management_Emails,f'Appearance Request Form Processed ({requestform[9].replace("Event Title ","")})',f'The request form sent by {msg_dict["from"]} was processed and added to the spreadsheet.')
                elif eventdate - today > timedelta(days=event_confirmation_days):
                    gmail.send(service, await utils.GetEmailList(),f'NEW WOLFIE SHIFT POSTED -- {reqdate} -- {requestform[9].replace("Event Title ","")}',f'A shift on {await utils.wkday(reqdate)} {reqdate} has been posted!{nl}{nl}Event Location: {requestform[14].replace("Location ","")}{nl}Event Time: {requestform[13].replace("Time of requested appearance ","")}{nl}{nl}Reply to this email to sign up!')
                    gmail.send(service, Management_Emails,f'Appearance Request Form Processed ({requestform[9].replace("Event Title ","")})',f'The request form sent by {msg_dict["from"]} was processed and added to the spreadsheet.')
            else:
                gmail.send(service, await utils.GetEmailList(),f'Appearance Request Form Processing Failed ({requestform[9].replace("Event Title ","")})',f'The request form sent by {msg_dict["from"]} has too quick of a turn around to be processed and added to the spreadsheet.')
        try: gmail.mark_as_read(service,"in:inbox subject:WOLFIE APPEARANCE REQUEST FORM Submission")
        except: pass

    async def EmailConfirmation():                                              # Checks for responses to sent emails
        nl = '\n'
        try:
            m = gmail.search_messages(service, "subject:CONFIRM WOLFIE SHIFT ", "in:unread in:inbox")
        except:
            m = []
        for msg in m:
            msg_dict = gmail.read_message(service, msg)
            title = msg_dict["subject"].split(" -- ")
            dates = pygsheets.Worksheet.find(wolfie_schedule,f'{title[1]}',cols = (1,2))
            for event in dates:
                print(event)
                row = event.row
                c1 = wolfie_schedule.cell((row,3))
                print(c1.value)
                if title[2].lower() in c1.value.lower():
                    print("Event Found!")
                    sender = msg_dict["from"].split("<")[-1].replace(">","")
                    print(sender)
                    from_cell = pygsheets.Worksheet.find(contact_info,sender,cols = (5,7),matchCase=False)
                    print(from_cell)
                    from_row = from_cell[0].row
                    from_name = contact_info.cell(f"A{from_row}").value
                    final_cell = pygsheets.Worksheet.find(wolfie_schedule,f'{from_name}',cols = (8,9),rows=(row,row),matchCase=False)
                    print(final_cell)
                    final_col = final_cell[0].col
                    if final_col == 8: wolfie_schedule.update_value(f"O{row}", "x")
                    elif final_col == 9: wolfie_schedule.update_value(f"P{row}", "x")
                    gmail.send(service,sender,f"Shift Confirmation Recieved!",f'Thank you for confirming your shift for "{title[2]}"{nl}{nl}Contact {Marketing_Director} or {Project_Maintainer} if you have a sudden availability change.')
        try:
            gmail.mark_as_read(service,"subject:CONFIRM WOLFIE SHIFT ")
            print("Confirmations cleared")
        except:
            pass
        # ------------------------------- #
        try:
            m = gmail.search_messages(service, "subject:WOLFIE EVENTS WEEK OF ", "in:unread in:inbox")
        except:
            m = []
        for msg in m:
            msg_dict = gmail.read_message(service, msg)
            title = msg_dict["subject"].split(" -- ")
            date_range = title[1].split(" - ")
            if date_range[0] == weekapi.cell("A2").value:
                print(title)
                print(date_range)
                print(msg_dict)
                email_body = msg_dict["body"].split("<wolfie.seawolf.bot@gmail.com> wrote:\r\n\r\n> The Following events need to be filled this week:")[0]
                email_body = list(email_body)
                print(email_body)
                for char in email_body:
                    try:
                        char = int(char)
                        event = week_events[char][3]
                        print(event)
                        print(char)
                        final_event = pygsheets.Worksheet.find(wolfie_schedule,event,cols=(3,3))
                        print(final_event)
                        sender_email = msg_dict["from"].split("<")[-1].replace(">","")
                        print(sender_email)
                        sender_cell = pygsheets.Worksheet.find(contact_info,sender_email,cols=(6,6))[0]
                        sendername = contact_info.cell(f'A{sender_cell.row}').value
                        sender = sendername.replace(" ","")
                        print(sender)
                        row = final_event[0].row
                        wolfie = wolfie_schedule.cell(f"H{row}").value
                        spotters = wolfie_schedule.cell(f"I{row}").value
                        wolfies = wolfie.replace(" ","").split(",")
                        spotters = spotters.replace(" ","").split(",")
                        staff = wolfies + spotters
                        print(staff)
                        wolfcount = int(wolfie_schedule.cell(f"G{row}").value)
                        if sender not in staff:
                            if len(wolfies) != wolfcount:
                                wolfie_schedule.update_value(f"H{row}",wolfie + ", " + sendername)
                                gmail.send(service,sender_email,"Wolfie Shift Request Approved",f'You have been confirmed as a WOLFIE for the event "{final_event[0].value}"{nl}{nl}If you have a change in availability you can remove yourself from this event on the spreadsheet.')
                            elif wolfie_schedule.cell(f"I{row}").value == "":
                                wolfie_schedule.update_value(f"I{row}", sendername)
                                gmail.send(service,sender_email,"Wolfie Shift Request Approved",f'You have been confirmed as a SPOTTER for the event "{final_event[0].value}"{nl}{nl}If you have a change in availability you can remove yourself from this event on the spreadsheet.')
                            else:
                                gmail.send(service,sender_email,"Wolfie Shift Request Denied",f'The event "{final_event[0].value}" appears to be filled! If you believe this is a mistake, you can check the spreadsheet.{nl}{nl}If this was a mistake, please reach out to {Project_Maintainer} so he can fix my code!')
                        else:
                            gmail.send(service, sender_email,"Wolfie Shift (Already Assigned)",f'At the time of your request, you were already assigned to the event "{final_event[0].value}". Looking forward to seeing you there!{nl}{nl}If this is an error, please reach out to {Project_Maintainer} so he can fix my code')
                        break
                    except:
                        raise
        try:
            gmail.mark_as_read(service, "in:unread in:inbox subject:WOLFIE EVENTS WEEK OF ")
            print("Week of emails cleared")
        except:
            pass
        # ------------------------------- #
        try:
            m = gmail.search_messages(service, "subject:NEW WOLFIE SHIFT POSTED ", "in:unread in:inbox")
        except:
            m = []
        for msg in m:
            msg_dict = gmail.read_message(service, msg)
            title = msg_dict["subject"].split(" -- ")
            dates = pygsheets.Worksheet.find(wolfie_schedule,f'{title[1]}',cols = (1,2))
            for event in dates:
                print(event)
                row = event.row
                c1 = wolfie_schedule.cell((row,3))
                print(c1.value)
                if title[2].lower() in c1.value.lower():
                    print("Event Found!")
                    sender = msg_dict["from"].split("<")[-1].replace(">","")
                    print(sender)
                    from_cell = pygsheets.Worksheet.find(contact_info,sender,cols = (5,7),matchCase=False)
                    print(from_cell)
                    from_row = from_cell[0].row
                    from_name = contact_info.cell(f"A{from_row}").value
                    print(from_name)
                    wolfie = wolfie_schedule.cell(f"H{row}").value
                    spotter = wolfie_schedule.cell(f"I{row}").value
                    wolfies = wolfie.replace(" ","").split(",")
                    spotters = spotter.replace(" ","").split(",")
                    wolfcount = int(wolfie_schedule.cell(f"G{row}").value)
                    staff = wolfies + spotters
                    print(staff)
                    if from_name.replace(" ","") not in staff:
                        if len(wolfies) != wolfcount:
                            if wolfies[0] == "": string = from_name
                            else: string = wolfie + ", " + from_name
                            wolfie_schedule.update_value(f"H{row}",string)
                            gmail.send(service,sender,"Wolfie Shift Request Approved",f'You have been confirmed as a WOLFIE for the event "{c1.value}"{nl}{nl}If you have a change in availability you can remove yourself from this event on the spreadsheet.')
                        elif wolfie_schedule.cell(f"I{row}").value == "":
                            wolfie_schedule.update_value(f"I{row}", from_name)
                            gmail.send(service,sender,"Wolfie Shift Request Approved",f'You have been confirmed as a SPOTTER for the event "{c1.value}"{nl}{nl}If you have a change in availability you can remove yourself from this event on the spreadsheet.')
                        else:
                            gmail.send(service,sender,"Wolfie Shift Request Denied",f'The event "{c1.value}" appears to be filled! If you believe this is a mistake, you can check the spreadsheet.{nl}{nl}If this was a mistake, please reach out to {Project_Maintainer} so he can fix my code!')
                    else:
                        gmail.send(service, sender,"Wolfie Shift (Already Assigned)",f'At the time of your request, you were already assigned to the event "{c1.value}". Looking forward to seeing you there!{nl}{nl}If this is an error, please reach out to {Project_Maintainer} so he can fix my code')
        try:
            gmail.mark_as_read(service, "in:unread in:inbox subjectNEW WOLFIE SHIFT POSTED ")
            print("New shift signups cleared")
        except:
            pass
    
#OLD ON READY
#x = 1
#    date = "1"
#    return
#    print("looping")
#    while date != "":
#        date = weekapi.cell(f"B{x}").value
#        time = weekapi.cell(f"C{x}").value
#        name = weekapi.cell(f"E{x}").value
#        loca = weekapi.cell(f"D{x}").value
#        week_events[x] = ["CHK-SHT",date, time, name, loca]
#        print(x)
#        x += 1
#    print(week_events)
#    await main()
#    WolfieAutomation.LookForNewEmails.start()
#    WolfieAutomation.WeeklyEventEmail.start()
#    WolfieAutomation.DailyCheck.start()
