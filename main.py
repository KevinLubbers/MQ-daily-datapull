# Script to automate build process of creating a daily Milquote disk

import os, pyautogui, openpyxl, time, sys, msvcrt, stat, re
import datetime
from datetime import date
import shutil
from shutil import copy
import subprocess
import pywinauto
import requests
import json


# Global file locations

# Location of Excel file
WORKBOOK_LOCATION = r"C:\PCSTransfer\Version List.xlsx"

# Location of executable for part two application
PCSTFR_LOCATION = r"C:\Program Files\OMSC\PCS Transfer 12\PCSTFR.EXE"

# Location of executable for part 4 application
INSTALLSHIELD_LOCATION = r"C:\Program Files (x86)\InstallShield\2010\System"

# Location of executable for part 6 application
ROXIO_LOCATION = r"C:\Program Files (x86)\Common Files\Roxio Shared\10.0\Roxio Central36\Main\Roxio_Central36.exe"

# Write location for daily email subject line
EMAIL_SUBJECT = r"\\MQPROD7\Users\MQPGMR\Desktop\MQ_Daily_Disc\subject.txt"

# Part 3 file locations
DEVELOPMENT_PATH = r'C:\Development\MQ6_DB12'
DB_FOLDER_PATH = r'C:\db'
DB_BACKUP_PATH = r'C:\Users\MQPGMR\Desktop\Backups\db_backup'

# Part 4 file locations
MQII_FILE_LOCATION = r"C:\InstallShield 2010 Projects\Milquote II Version 7\Milquote II Version 7.ism"
LOG_FILE_LOCATION = r'C:\InstallShield 2010 Projects\Milquote II Version 7\Media\SINGLE_EXE_IMAGE\Log Files'

# Part 5 file locations
CD_PATH = r'C:\InstallShield 2010 Projects\Milquote II Version 7\Media\SINGLE_EXE_IMAGE\Disk Images\Disk1'
DISK_PATH = r'c:\MQIIv7_CD'
DISK_BACKUP_PATH = r'C:\Users\MQPGMR\Desktop\Backups\disk_backup'

# Part 6 file locations
PCS_FOLDER = r'\\sambadc\briantemp\MQ Process Disc Here\Edwin Morales\PCS MQ DISC'
EDWIN_FOLDER = r'\\sambadc\briantemp\MQ Process Disc Here\Edwin Morales'
BACKUP_ISO_FOLDER = r'C:\Users\MQPGMR\Desktop\Backups\old_build'
BACKUP_PCS_FOLDER = r'C:\Users\MQPGMR\Desktop\Backups\old_build\PCS MQ DISC'
BUILD_FILE_LOCATION = r"C:\MQII_CD_Projects\MQIIv7_CD.roxio"
NEW_MQ = r"\\MQPROD7\Users\MQPGMR\Desktop\MQ_Daily_Disc"


# ---------------------------------------------------------------------
# Miscelaneous
# ---------------------------------------------------------------------

def application_is_open(application_name):
    time.sleep(5)
    processes = subprocess.Popen('tasklist', stdin=subprocess.PIPE, stderr=subprocess.PIPE, stdout=subprocess.PIPE).communicate()[0]
    return application_name in str(processes)


# Wait number of seconds and call system pause if there is any input
def wait_for_user(sec):
    user_pause = False
    for remaining in range((sec * 10), -1, -1):
        if msvcrt.kbhit():
            print('\n')
            os.system("pause")
            return str(msvcrt.getch())[2]
        sys.stdout.write('\r')
        sys.stdout.write("Continuing in ({:0.1f}), press any key to pause.".format(remaining / 10))
        sys.stdout.flush()
        time.sleep(0.1)
    return None

def write_subject(version):

    months = {
        '01': "January",
        '02': "February",
        '03': "March",
        '04': "April",
        '05': "May",
        '06': "June",
        '07': "July",
        '08': "August",
        '09': "September",
        '10': "October",
        '11': "November",
        '12': "December"
    }

    # Subject line format:
    # MQII v7 <month> <year> Release <release> Test CD <month>/<date>/<year> <hour>:<time> Version #<version number>
    # EX) MQII v7 February 2020 Release B Test CD 02/12/20 9:30 AM Version #147.185.1666
    subject = "MQII v7 {} {} Release {} Test CD {} {} Version #{}"

    # Get the date
    month = months[str(datetime.datetime.today())[5:7]]
    year = str(datetime.datetime.today())[0:4]
    full_date = format_date()
    today = str(full_date["month"]) + "/" + str(full_date["day"]) + "/" + str(full_date["year"])

    # Format the release
    release_num = str(version["database"]) + '.' + str(version["software"]) + '.' + str(version["control"])
    release_letter = str(version["release"])[7:10].strip()

    # Get current time
    hr = int(datetime.datetime.now().strftime('%H'))
    min = int(datetime.datetime.now().strftime('%M')) + 25
    if min > 59:
        min %= 60
        hr += 1
    release_time = str(hr) + ':' + str(min).zfill(2)

    # Write to file
    f = open(EMAIL_SUBJECT, "w")
    f.write(subject.format(month, year, release_letter, today, release_time, release_num))
    f.close()
    return subject.format(month, year, release_letter, today, release_time, release_num)


# ---------------------------------------------------------------------
# PART 1: EXCEL
# ---------------------------------------------------------------------
def get_last_version(sheet):
    r = 900
    cell = sheet.cell(row=r, column=19)
    while cell.value is not None:
        last_row = r
        r += 1
        cell = sheet.cell(row=r, column=19)
    last_date = sheet.cell(row=last_row, column=19).value
    database = sheet.cell(row=last_row, column=20).value
    software = sheet.cell(row=last_row, column=21).value
    control = sheet.cell(row=last_row, column=22).value
    release = sheet.cell(row=last_row, column=25).value

    version = {
        "date": last_date,
        "database": database,
        "software": software,
        "control": control,
        "release": release
    }

    return last_row, version


# Prompt user to ensure version number/date/release are all correct
# - provides option to correct values if incorrect
def correct_release(release):
    if get_date() not in release:
        split_release = release.split(' ')
        split_release[1] = get_date()
        split_release[2] = 'A'
        updated_release = ""
        for val in split_release:
            updated_release += val + ' '
        return updated_release

    if "TEST" not in release:
        split_release = release.split(' ')
        split_release[2] = chr(ord(str(split_release[2])) + 1)
        updated_release = split_release[0] + ' '
        updated_release += split_release[1] + ' '
        updated_release += split_release[2] + ' '
        updated_release += 'TEST '
        updated_release += split_release[3]
        return updated_release

    return release


# Write new version to excel sheet
def write_to_sheet(sheet, version, location):
    new_row = location + 1
    sheet['S' + str(new_row)] = version["date"]
    sheet['T' + str(new_row)] = version["database"]
    sheet['U' + str(new_row)] = version["software"]
    sheet['V' + str(new_row)] = version["control"]
    sheet['W' + str(new_row)] = version["date"]
    sheet['Y' + str(new_row)] = version["release"]


# Prints current version in a human-readable format
def print_version(version):
    print(str(version["date"]) + '\nVersion ' + str(version["database"]) + '.'
          + str(version["software"]) + '.' + str(version["control"]) + " "
          + str(version["release"]))


def update_version(version):

    while True:
        print('\nWhich value is incorrect?')
        print('1. Date')
        print('2. Version')
        print('3. Release')
        print('4. None')
        select = input()

        if select == '1':
            print('Enter new date: ', end='')
            version["date"] = input()

        elif select == '2':
            print('Enter new version: ', end='')
            v = input()
            version["database"], version["software"], version["control"] = v.split('.')

        elif select == '3':
            print('Enter new release: ', end='')
            version["release"] = input()

        elif select == '4':
            return version

        else:
            print('INVALID.')

        print('Updated values:')
        print_version(version)
        print('Are new values correct? (y/n) ', end='')
        select = input()
        if select == 'y' or select == 'Y':
            return version


def get_date():
    today = str(datetime.datetime.today())
    m = (today.split('-'))[1]
    months = {
        '01': "JAN",
        '02': "FEB",
        '03': "MAR",
        '04': "APR",
        '05': "MAY",
        '06': "JUN",
        '07': "JUL",
        '08': "AUG",
        '09': "SEP",
        '10': "OCT",
        '11': "NOV",
        '12': "DEC"
    }
    return months[m]


def format_date():
    # .split() split date into sections by '-' character
    # .lstrip() - leading strip, remove leading zeros
    return {"month": str(datetime.date.today()).split('-')[1].lstrip('0'), "day": str(datetime.date.today()).split('-')[2].lstrip('0'),
            "year": str(datetime.date.today()).split('-')[0]}


# Searches Excel document for most recent entry and adds a new one
def update_workbook(workbook_location):

    workbook = openpyxl.load_workbook(workbook_location)
    sheet = workbook.active
    last_location, last_version = get_last_version(sheet)
    today = format_date()
    new_version = {
        "date": today["month"] + '/' + today["day"] + '/' + today["year"],
        "database": last_version["database"],
        "software": last_version["software"],
        "control": last_version["control"] + 1,
        "release": last_version["release"]
    }

    # Ensure release is correct
    new_version["release"] = correct_release(new_version["release"])

    print('Most recent entry found: ')
    print_version(last_version)

    print('\nUpdated values:')
    print_version(new_version)

    response = None
    wait_time = 60

    for remaining in range(wait_time*10, -1, -1):
        if msvcrt.kbhit():
            print()
            response = str(msvcrt.getch())[2]
            break
        sys.stdout.write('\r')
        sys.stdout.write("Are updated values correct? y ({:0.1f}) / n ".format(remaining/10))
        sys.stdout.flush()
        time.sleep(0.1)

    if response == 'n' or response == 'N':
        new_version = update_version(new_version)

    write_to_sheet(sheet, new_version, last_location)
    workbook.save(workbook_location)

    return new_version


# ---------------------------------------------------------------------
# PART 2: Run PCSTFR.exe
# ---------------------------------------------------------------------

def build_new_version(pt_two_loc, version):

    # Loop continues until retry limit is exceeded or build is complete
    retry_limit = 2
    while True:

        if retry_limit <= 0:
            raise Exception("Retry limit exceeded, please complete part two manually.")

        # open and select application -- Filename: PCSTFR.EXE
        app = pywinauto.Application().start(pt_two_loc)
        win = app.window(title='Transfer Menu')
        win.wait('visible') # Wait until application is visible

        # Start over if application is closed
        if not application_is_open("PCSTFR"):
            retry_limit -= 1
            continue

        # Navigate to database transfer and execute
        win.wrapper_object().menu_select("Select -> MQII2 Version")

        # Input new database values
        time.sleep(5)
        print('Creating newest version...')
        win.wrapper_object().menu_select("Process -> Add")
        pyautogui.typewrite(version["date"])
        pyautogui.press('tab')
        pyautogui.typewrite(str(version["database"]))
        pyautogui.press('tab')
        pyautogui.typewrite(str(version["software"]))
        pyautogui.press('tab')
        pyautogui.typewrite(str(version["control"]))
        pyautogui.press('enter')

        # Start over if application is closed
        if not application_is_open("PCSTFR"):
            retry_limit -= 1
            continue

        # When finished, close application
        for i in range(4):
            pyautogui.press('tab')
        pyautogui.press('enter')
        time.sleep(5)
        win.wrapper_object().menu_select("File -> Exit")
        return

    print('Complete')


# ---------------------------------------------------------------------
# PART 3: Move Database files
# ---------------------------------------------------------------------

def move_db_files():

    print('Moving database files... ')

    # Dictionary of required files and average file-sizes
    db_file_dict = {
        "MQII1_12.DB":3150000,
        "MQII2_12.DB":11394000,
        "MQIISAO.DBR":57288000,
        "MQIISCC.DBR":41485000,
        "MQIISCD.dbR":32131000,
        "MQIISDL.DBR":8258000,
        "MQIISFV.DBR":609486000,
        "MQIISLD.DBR":73992000,
        "MQIISLO.DBR":270445000,
        "MQIISMO.DBR":711868000,
        "MQIISOG.DBR":15430000,
        "MQIISOTH.DBR":33762000,
        "MQIISPR.DBR":109658000,
        "MQIISSB.DBR":18680000
    }

    # Ensure all required files are present in /DB folder
    for file in os.listdir(DB_FOLDER_PATH):
        if file not in db_file_dict:
            print("Required DB file missing, please contact Bob.")
            os.system("pause")
            break
        value = os.path.getsize(DB_FOLDER_PATH + "\\" + file)
        target = db_file_dict[file]

        # check whether file is within 20% of average size
        # if value > (target * 1.20) or value < (target * 0.80):
        #if value > (target * 1.50) or value < (target * 0.50):
            #print("Invalid file size detected, please contact Bob.")
            #os.system("pause")
            #break

    # Create db backup
    for file in os.listdir(DB_BACKUP_PATH):
        sys.stdout.write('\r')
        sys.stdout.write(' ' * 40)
        sys.stdout.flush()

        sys.stdout.write('\r')
        sys.stdout.write("Removing backup: " + str(file))
        sys.stdout.flush()

        # Remove old Backup files
        os.chmod(DB_BACKUP_PATH + '\\' + file, stat.S_IWRITE)
        os.remove(DB_BACKUP_PATH + '\\' + file)

    for file in os.listdir(DB_FOLDER_PATH):
        sys.stdout.write('\r')
        sys.stdout.write(' ' * 40)
        sys.stdout.flush()

        sys.stdout.write('\r')
        sys.stdout.write("Backing up " + str(file))
        sys.stdout.flush()

        copy(DB_FOLDER_PATH + '\\' + file, DB_BACKUP_PATH)

    # Remove and replace old db files
    for file in os.listdir(DB_FOLDER_PATH):
        if(re.search('(?i).db', file)): # Grab all files ending in .db
            sys.stdout.write('\r')
            sys.stdout.write(' ' * 40)
            sys.stdout.flush()

            sys.stdout.write('\r')
            sys.stdout.write("Removing " + str(file))
            sys.stdout.flush()

            # Remove file from Dev path
            os.chmod(DEVELOPMENT_PATH + '\\' + file, stat.S_IWRITE)
            os.remove(DEVELOPMENT_PATH + '\\' + file)

            # Paste new file into Dev path
            os.chmod(DB_FOLDER_PATH + '\\' + file, stat.S_IWRITE)
            copy(DB_FOLDER_PATH + '\\' + file, DEVELOPMENT_PATH)
        os.remove(DB_FOLDER_PATH + '\\' + file)

    print('\nComplete!')


# ---------------------------------------------------------------------
# PART 4: Run Change Milquote II Version
# ---------------------------------------------------------------------

def part_4(mq_location, version):

    retry_limit = 2
    while True:

        if retry_limit <= 0:
            raise Exception("Retry limit exceeded, please complete part four manually.")

        # open and select application -- Filename: PCSTFR.EXE
        app = pywinauto.Application().start(mq_location + r'\isdev.exe')
        time.sleep(10)
        win = app.window(title='InstallShield')

        # Open MQII file
        pyautogui.press('alt')
        pyautogui.press('f')
        pyautogui.press('o')
        time.sleep(0.5)
        for i in range(6):
            pyautogui.press('tab')
        pyautogui.typewrite(MQII_FILE_LOCATION)
        time.sleep(0.1)
        pyautogui.press("enter")

        # Start over if application is closed
        if not application_is_open("isdev"):
            retry_limit -= 1
            continue

        # Open string editor
        pyautogui.press('alt')
        pyautogui.press('g')
        pyautogui.press('u')
        pyautogui.press('s')

        # Start over if application is closed
        if not application_is_open("isdev"):
            retry_limit -= 1
            continue

        # Select version number
        pyautogui.press('tab')
        pyautogui.press('right')
        pyautogui.press('right')
        pyautogui.press('right')

        # Start over if application is closed
        if not application_is_open("isdev"):
            retry_limit -= 1
            continue

        # Update version number
        v_format = str(version["database"]) + '.' + str(version["software"]) + '.' + str(version["control"])
        pyautogui.typewrite(v_format)
        pyautogui.press('enter')

        # Start over if application is closed
        if not application_is_open("isdev"):
            retry_limit -= 1
            continue
        pyautogui.press('f7')   # Click Build
        time.sleep(1)

        # File is created in this dir:
        # C:\InstallShield 2010 Projects\Milquote II Version 7\Media\SINGLE_EXE_IMAGE\Log Files
        # filename:
        # <month>-<date>-<year> <hour>-<minute>-<second> <AM/PM>.txt
        today = format_date()
        td = today["month"] + '-' + today["day"] + '-' + today["year"]
        found = False
        spinner = r'/-\|'
        iter = 0
        while found is False:
            for file in os.listdir(LOG_FILE_LOCATION):
                if re.search(td, file):
                    try:
                        read = open(LOG_FILE_LOCATION + '\\' + file, 'r')
                        found = True
                        read.close()
                    except Exception as e:
                        sys.stdout.write('\r')
                        iter += 1
                        if iter == 4:
                            iter = 0
                        sys.stdout.write("Building " + spinner[iter])
                        sys.stdout.flush()
                        time.sleep(0.5)
                    break

        pyautogui.press('alt')
        pyautogui.press('f')
        pyautogui.press('x')
        return


# ---------------------------------------------------------------------
# PART 5: Run copy batch
# ---------------------------------------------------------------------
def copy_cd_contents():

    print('Moving disk files... ')

    # Create disk backup
    for file in os.listdir(CD_PATH):
        sys.stdout.write('\r')
        sys.stdout.write(' ' * 40)
        sys.stdout.flush()

        sys.stdout.write('\r')
        sys.stdout.write("Backing up " + str(file))
        sys.stdout.flush()
        copy(CD_PATH + '\\' + file, DISK_BACKUP_PATH)

    # Create disk backup
    for file in os.listdir(CD_PATH):
        sys.stdout.write('\r')
        sys.stdout.write(' ' * 40)
        sys.stdout.flush()

        sys.stdout.write('\r')
        sys.stdout.write("Copying " + str(file))
        sys.stdout.flush()

        copy(CD_PATH + '\\' + file, DISK_PATH)

    print('\nComplete!')

# ---------------------------------------------------------------------
# PART 6: Create .iso file
# ---------------------------------------------------------------------

def part_6(build_location, email_string):

    # Delete old files
    print('Removing old files...')

    # Except for file deletion
    try:
        # Remove files from PCS folder
        '''
        for file in os.listdir(PCS_FOLDER):
            rm = PCS_FOLDER + '\\' + file

            sys.stdout.write('\r')
            sys.stdout.write(' ' * 40)
            sys.stdout.flush()

            sys.stdout.write('\r')
            sys.stdout.write("Removing " + str(file))
            sys.stdout.flush()

            if os.path.isfile(rm):  # Remove files
                copy(rm, BACKUP_PCS_FOLDER)
                os.remove(rm)

            elif os.path.isdir(rm): # Remove directories
                shutil.rmtree(BACKUP_PCS_FOLDER + '\\' + file)
                shutil.copytree(rm, BACKUP_PCS_FOLDER + '\\' + file)
                shutil.rmtree(rm)

        for file in os.listdir(EDWIN_FOLDER):
            rm = EDWIN_FOLDER + '\\' + file
            if os.path.isfile(rm):
                copy(rm, BACKUP_ISO_FOLDER)
                try:
                    sys.stdout.write('\r')
                    sys.stdout.write(' ' * 40)
                    sys.stdout.flush()

                    sys.stdout.write('\r')
                    sys.stdout.write("Removing " + str(file))
                    sys.stdout.flush()

                    os.remove(rm)
                except:
                    print('\nERROR: Could not remove ' + str(rm) + '\n')
        '''
    except:
        print('\nERROR: unable to delete existing files, try again later.\n')


    # Build new .iso
    retry_limit = 2
    while True:    # Continue trying to build until disk builds successfully

        if retry_limit <= 0:
            raise Exception("Retry limit exceeded, please complete part six manually.")

        # Open application and relevant file
        print('\nBuilding Disk...')
        app = pywinauto.Application().start(build_location)
        time.sleep(10)
        pyautogui.press('alt')
        time.sleep(0.1)
        pyautogui.press('F')
        time.sleep(0.1)
        pyautogui.press('o')
        time.sleep(2)
        pyautogui.typewrite(BUILD_FILE_LOCATION)
        time.sleep(0.5)
        pyautogui.press("enter")

        # full screen
        time.sleep(10)
        pyautogui.hotkey('alt', 'space')
        time.sleep(0.2)
        pyautogui.press('x')

        # Start over if application is closed
        if not application_is_open("Roxio"):
            retry_limit -= 1
            continue

        # Navigate to database transfer and execute
        for _ in range(28):
            pyautogui.press('tab')
            time.sleep(0.2)
        time.sleep(1)
        pyautogui.press('down')
        pyautogui.press('down')

        # Start over if application is closed
        if not application_is_open("Roxio"):
            retry_limit -= 1
            continue
        '''
        pyautogui.press('end')
        pyautogui.press('backspace')
        pyautogui.press('backspace')
        pyautogui.typewrite('iso')
        '''
        pyautogui.hotkey('shift', 'tab')
        pyautogui.hotkey('shift', 'tab')
        time.sleep(0.5)
        pyautogui.press('end')
        time.sleep(0.5)
        pyautogui.press('enter')
        time.sleep(0.5)
        pyautogui.press('tab')
        pyautogui.press('tab')
        time.sleep(0.5)
        pyautogui.typewrite('today.iso')
        pyautogui.press('enter')
        time.sleep(10)
        

        # Start over if application is closed
        if not application_is_open("Roxio"):
            retry_limit -= 1
            continue

        # This is where the save location is selected
        '''
        for i in range(4):
            pyautogui.press('tab')
        pyautogui.press('down')
        pyautogui.press('e')
        pyautogui.press('enter')
        time.sleep(5)
        pyautogui.press('enter')
        time.sleep(10)
        '''
        pyautogui.press('tab')
        pyautogui.press('tab')
        pyautogui.press('enter')

        # Start over if application is closed
        if not application_is_open("Roxio"):
            retry_limit -= 1
            continue

        # Wait until build is complete and close application
        while application_is_open("Roxio"):
            pyautogui.press('alt')
            pyautogui.press('f')
            pyautogui.press('e')
            pyautogui.press('enter')
            time.sleep(2)

        # Validate that .iso has been created.
        # Look for filename: "Image_<year><month><day>_<hour><minute>"
        #today = format_date()
        #iso_name = "Image_" + today["year"][2:4] + today["month"].zfill(2) + today["day"].zfill(2)
        iso_name = "today.iso"
        iso_path = NEW_MQ + r"\today.iso"
        new_name = NEW_MQ + "\\" + email_string.replace("/", "_").replace(".", "_").replace(":", "_").replace("#", "_") + r".iso"
        

        for file in os.listdir(NEW_MQ):
            if file == iso_name:
                os.rename(iso_path, new_name)
                return email_string

        print("\n\nError building .iso file, trying again...\n\n")
        retry_limit -= 1


# ---------------------------------------------------------------------
#
# MAIN CODE
#
# ---------------------------------------------------------------------

print('\nExecuting:')

print('\n\nPart 1...')
try:
    version = update_workbook(WORKBOOK_LOCATION)
except Exception as err:
    print('\nError executing part 1: ' + str(err) + "\n\n")
    os.system("pause")

try:
    email_string = write_subject(version)
except Exception as err:
    print('\nError writing email subject line: ' + str(err) + "\n\n")

print('\n\nPart 2...')
try:
    build_new_version(PCSTFR_LOCATION, version)
    wait_for_user(30)
except Exception as err:
    print('\nError executing part 2: ' + str(err) + "\n\n")
    os.system("pause")


print('\n\nPart 3...')
try:
    move_db_files()
    wait_for_user(30)
except Exception as err:
    print('\nError executing part 3: ' + str(err) + "\n\n")
    os.system("pause")


print('\n\nPart 4...')
try:
    part_4(INSTALLSHIELD_LOCATION, version)
    wait_for_user(30)
except Exception as err:
    print('\nError executing part 4: ' + str(err) + "\n\n")
    os.system("pause")


print('\n\nPart 5...')
try:
    copy_cd_contents()
    wait_for_user(30)
except Exception as err:
    print('\nError executing part 5: ' + str(err) + "\n\n")
    os.system("pause")

print('\n\nPart 6...')
try:
    subject = part_6(ROXIO_LOCATION, email_string)
except Exception as err:
    print('\nError executing part 6: ' + str(err) + "\n\n")
    os.system("pause")


print('\nDisk build completed.\n')
print('\nStarting Upload to OneDrive\n')
time.sleep(5)

#begin add files
google_img = './mq_screenshots/google.png'
explorer_img = './mq_screenshots/explorer2.png'
bookmark_img = './mq_screenshots/bookmark.png'
checkbox = './mq_screenshots/checkbox.png'
path_img = './mq_screenshots/path.png'

mq_drive_path = r"C:\MQIIv7_CD"


#open google
'''DEPRECATED
google_location = pyautogui.locateCenterOnScreen(google_img)
pyautogui.click(google_location, button='right')
time.sleep(1)
pyautogui.typewrite('n')
time.sleep(1)
pyautogui.press('enter')
time.sleep(2)
'''
#open google and nav to OneDrive URL
pyautogui.press('winleft')
time.sleep(2)
pyautogui.typewrite('chrome')
time.sleep(1)
pyautogui.press('enter')
time.sleep(2)
onedrive_url = "hidden for security reasons"
pyautogui.typewrite(onedrive_url)
pyautogui.press('enter')
time.sleep(10)

#click correct OneDrive bookmark
'''DEPRECATED
bookmark_location = pyautogui.locateCenterOnScreen(bookmark_img)
pyautogui.click(bookmark_location)
time.sleep(10)
'''

#add files in OneDrive
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('space')

time.sleep(3)
pyautogui.press('down')
time.sleep(3)
pyautogui.press('space')
time.sleep(2)

#click path url
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('space')
time.sleep(1)
pyautogui.typewrite(mq_drive_path)
time.sleep(1)
pyautogui.press('enter')

time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.hotkey('ctrl', 'a')
time.sleep(1)
pyautogui.press('enter')
time.sleep(1)
#end add files


time.sleep(3)


#open new window for add folder
'''DEPRECATED
pyautogui.click(google_location, button='right')
time.sleep(1)
pyautogui.typewrite('n')
time.sleep(1)
pyautogui.press('enter')
time.sleep(2)
'''

#open google and nav to OneDrive URL
pyautogui.press('winleft')
time.sleep(2)
pyautogui.typewrite('chrome')
time.sleep(1)
pyautogui.press('enter')
time.sleep(2)
#no need to redeclare URL
pyautogui.typewrite(onedrive_url)
pyautogui.press('enter')
time.sleep(10)

#click correct OneDrive bookmark
'''DEPRECATED
bookmark_location = pyautogui.locateCenterOnScreen(bookmark_img)
pyautogui.click(bookmark_location)
time.sleep(10)
'''

#add folder in OneDrive
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('tab')
time.sleep(.5)
pyautogui.press('space')


time.sleep(3)
pyautogui.press('down')
time.sleep(.5)
pyautogui.press('down')
time.sleep(.5)
pyautogui.press('space')
time.sleep(3)

#click path url
pyautogui.press('tab')
pyautogui.press('tab')
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('space')
time.sleep(1)
pyautogui.typewrite(mq_drive_path)
pyautogui.press('enter')
time.sleep(1)
pyautogui.hotkey('shift', 'tab')
time.sleep(1)
pyautogui.hotkey('shift', 'tab')
time.sleep(1)
pyautogui.hotkey('shift', 'tab')
time.sleep(1)
pyautogui.hotkey('shift', 'tab')
time.sleep(1)
pyautogui.hotkey('shift', 'tab')
time.sleep(1)
#select Prereq Folder with spacebar
pyautogui.press('space')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('tab')
time.sleep(1)
pyautogui.press('enter')
time.sleep(3)
#Submit pop up to confirm
pyautogui.press('tab')
pyautogui.press('enter')
time.sleep(1)
#end add folder

#minimize both Chrome windows
time.sleep(1)
pyautogui.hotkey('alt', 'space')
time.sleep(1)
pyautogui.press('n')

time.sleep(5)

pyautogui.hotkey('alt', 'space')
time.sleep(1)
pyautogui.press('n')


print("Waiting for Files to Upload before sending email")
wait_time = 300

# Countdown loop
while wait_time > 0:
    print(f"\rTime remaining: {wait_time} seconds            ", end="", flush=True)
    time.sleep(1)
    wait_time -= 1



#API call to send Email to Daily MQ Group
#202 = Good, Email Sent       400/404/40* = BAD, No Email
#Contact Kevin - PCS
url = "hidden for security reasons"
headers = {"Content-Type": "application/json"}
data = {"subject": subject}

response = requests.post(url, headers=headers, json=data)

# Check the response status
print("\n" + str(response.status_code))
if response.status_code == 202:
    print("Email sent")
else:
    print("Email not sent - Contact Kevin Lubbers")
print(response.text)
os.system("pause")
