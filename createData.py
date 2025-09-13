#-------------------------------------------------------------------------------
# Name:        Sample Data Generator
# Purpose:  This script generates sample data sets for the AMI project.
#
# Author:      John Spence, Spatial Data Administrator, City of Bellevue
#
# Created:  
# Modified:  
# Modification Purpose: datea
#
#   ****** Load data to test bank 1st and then move X number of records in ToHost
#-------------------------------------------------------------------------------

# 888888888888888888888888888888888888888888888888888888888888888888888888888888
# ------------------------------- Configuration --------------------------------
# Pretty simple setup.  Just change your settings/configuration below.  Do not
# go below the "DO NOT UPDATE...." line.
#
# 888888888888888888888888888888888888888888888888888888888888888888888888888888

# Service Data Source
data_source = 'https://********************************/gisext/rest/services/COB_Utilities/AMI_wServiceConnection/MapServer/0/query?where=FACILITYID%3D%27XXX%27&outFields=FACILITYID&returnGeometry=true&outSR=4326&f=pjson'

# PyODBC confifguration
conn_params = ('Driver={ODBC Driver 17 for SQL Server};'  # This will require adjustment if you are using a different database.
                      r'Server=;'
                      'Database=WebGIS;'
                      'Trusted_Connection=yes;'  #Only if you are using a AD account.
#                      r'UID=YourUserName;'  # Comment out if you are using AD authentication.
#                      r'PWD=YourPassword'     # Comment out if you are using AD authentication.
                      )

conn_params_WRITE = ('Driver={ODBC Driver 17 for SQL Server};'  # This will require adjustment if you are using a different database.
                      r'Server='
                      'Database=AMITestData;'
                      'Trusted_Connection=yes;'  #Only if you are using a AD account.
#                      r'UID=YourUserName;'  # Comment out if you are using AD authentication.
#                      r'PWD=YourPassword'     # Comment out if you are using AD authentication.
                      )

# Where the Output will reside from the search
inCsv = r"C:\Users\****\Desktop\Excel"

# File Name Pre-Fix for the Output
fileprefix = 'AMI_'

# Generate Random Output based on random sample
custom_ouput = 1 # Set to 1 if you want to target by specific numbers

# Based on random sample
meter_count = 100

# Or by target by specific numbers
MC_meter_count = 2
ME_meter_count = 2  # Max available is 216
EI_meter_count = 16

# Attempt Happy Path Dates
happy_path_date = 0

# ------------------------------------------------------------------------------
# DO NOT UPDATE BELOW THIS LINE OR RISK DOOM AND DISPAIR!  Have a nice day!
# ------------------------------------------------------------------------------

# Import Python libraries
import time
import random
import datetime
import pyodbc
import re
import requests, json, collections, string, random
import os, sys, csv
from datetime import datetime
from datetime import timedelta
from os import listdir
from os.path import isfile, join

#-------------------------------------------------------------------------------
#
#
#                                 Functions
#
#
#-------------------------------------------------------------------------------

def createData():
    
    pullRecords()


def pullRecords():
    
    #Create Shipment info
    shipment_number = str(random.randint(1,9999999999))
    shipment_number = shipment_number.zfill(20)

    #Create Ship Date
    ship_date = datetime.now() - timedelta(days=10)
    ship_date = ship_date.strftime("%m/%d/%Y")

    physical_location = 'NoCode'
    
    pallet_number = str(random.randint(1,9999999999))
    box_number = 'Carton {}'.format(str(random.randint(1,9999999999)))
    stock_number_a = 'V716001'

    shipment_number = '\"{}\"'.format(shipment_number)
    shipment_date = '\"{}\"'.format(ship_date)
    physical_location = '\"{}\"'.format(physical_location)
    pallet_number = '\"{}\"'.format(pallet_number)
    box_number = '\"{}\"'.format(box_number)
    stock_number_a = '\"{}\"'.format(stock_number_a)

    if custom_ouput == 0:
        query_string = ("select Top {} * from [UTIL].[MV_FromHostFile] order by newid()").format(meter_count)

        query_conn = pyodbc.connect(conn_params)
        query_cursor = query_conn.cursor()
        query_cursor.execute(query_string)
        data = query_cursor.fetchall()
        query_cursor.close()
        query_conn.close()

    else:
        data = []

        query_string = ("select Top {} * from [UTIL].[MV_FromHostFile] where ProvidedMeterSizeCode >= '3' and ProvidedWorkType <> 'EI' order by newid()").format(ME_meter_count)

        query_conn = pyodbc.connect(conn_params)
        query_cursor = query_conn.cursor()
        query_cursor.execute(query_string)
        pull_data = query_cursor.fetchall()

        for row in pull_data:
            row[4] = 'ME'
            data.append(row)

        query_cursor.close()
        query_conn.close()

        query_string = ("select Top {} * from [UTIL].[MV_FromHostFile] where ProvidedMeterSizeCode < '3' and ProvidedWorkType <> 'EI' order by newid()").format(MC_meter_count)

        query_conn = pyodbc.connect(conn_params)
        query_cursor = query_conn.cursor()
        query_cursor.execute(query_string)
        pull_data = query_cursor.fetchall()

        captured = 0
        for row in pull_data:
            for check in data:
                if check[10] == row[10]:
                    print ('Skipping {}'.format(row[10]))
                    ## Create counter becuase you need to search the entire set. ##
                    captured += 1
                else:
                    captured += 0
            if captured == 0:
                data.append(row)
                captured = 0
            else:
                print ('Punted')
                captured = 0


        query_cursor.close()
        query_conn.close()

        query_string = ("select Top {} * from [UTIL].[MV_FromHostFile] where ProvidedWorkType = 'EI' order by newid()").format(EI_meter_count)

        query_conn = pyodbc.connect(conn_params)
        query_cursor = query_conn.cursor()
        query_cursor.execute(query_string)
        pull_data = query_cursor.fetchall()

        for row in pull_data:
            data.append(row)

        query_cursor.close()
        query_conn.close()

    count = 0
    for row in data:
        ImportTransactionType = row[1]
        PrimaryWorkCategory = row[2]
        MarketType = row[3] ##
        ProvidedWorkType = row[4] ##
        BusinessUnit = row[5]  ##
        Division = row[6]  
        District = row[7]  
        AccountNumber = row[8]  ##
        PremiseNumber = row[9]  ##
        ProvidedServicePoint = row[10]  ##
        ProvidedPassThrough = row[11]  ##
        WorkOrderNumber = row[12]
        Customername = row[13]
        CustomerPrimaryPhoneNumber = row[14]
        CustomerSecondaryPhoneNumber = row[15]
        CustomerEmailAddress = row[16]
        ServiceAddressStreetNumber = row[17]
        StreetNamePrefixDirection = row[18]
        ServiceAddressStreetName = row[19]
        ServiceAddressStreetSuffix = row[20]
        ServiceAddressStreetPostDirection = row[21]
        ServiceAddressSuite = row[22]
        ServiceAddressCity = row[23]
        ServiceAddressState = row[24]
        ServiceAddressZipCode = row[25]
        Cycle = row[26]
        MeterReadingRoute = row[27]
        MeterReadingSequence = row[28]
        ProvidedMeterManufacturer = row[29]  ##
        if ProvidedMeterManufacturer == None:
            ProvidedMeterManufacturer = 'Unknown'
        ProvidedMeterNumber = row[30]  ##
        ProvidedMeterStatus = row[31]  
        ProvidedMeterInformation = row[32]
        ProvidedMeterSizeCode = row[33]
        
        if ProvidedMeterSizeCode == 'UNK':
            ProvidedMeterSizeCode = 0
        else:
            ProvidedMeterSizeCode = float(row[33])
        
        ProvidedOtherAMRDeviceID = row[34]
        ProvidedMeterRevenueClass = row[35]
        ProvidedMeterNumberOfDials = row[36]
        ProvidedLastBillingReadingDate = row[37]
        ProvidedLastBilledreadingType = row[38]
        ProvidedLastbillingReading = row[39]
        ProvidedHighLimitReading = row[40]
        ProvidedMeterLocationCode = row[41]
        ProvidedMeterLocationCode2 = row[42]
        ProvidedMeterLocationDescription = row[43]
        ProvidedFreeFormAddress = row[44]
        ProvidedSpecialInstruction = row[45]
        ProvidedMeterreadingInstructions = row[46]
        ProvidedMeterRadingInstructionCode = row[47]
        ProvidedMeterReadingInstructionCode2 = row[48]
        ProvidedLockKeyNumber = row[49]
        ProvidedMeterChangeReason = row[50]
        ProvidedMailingAddressLine1 = row[51]
        ProvidedMailingAddressLine2 = row[52]
        ProvidedMailingAddressLine3 = row[52]
        ProvidedMailingAddressLine4 = row[53]
        ProvidedRegisterID = row[54]
        ProvidedRemoteRegisterIndicator = row[55]
        ProvidedRemoteRegisterID = row[56]
        ProvidedBillingUnits = row[57]
        ProvidedWaterMeterPipeSize = row[58]
        ProvidedWaterMeterRegisterType = row[59]
        ProvidedRegisterConfigurationType = row[60]
        InstallLeakSensorIndicator = row[61]
        ProvidedGasMeterRemoteIndexIndicator = row[62]
        ProvidedMeterHasCorrectorInstalled = row[63]
        ProviedCorrectorSerialNumber = row[64]
        ProvidedCorrectorModel = row[65]
        ProvidedGasMeterDriveRate = row[66]
        ProvidedGasMeterPressure = row[67]
        ProvidedGasMeterPressureCompensatedIndex = row[68]
        ProvidedGasMeterRequiresGasDayTake = row[69]
        ProvidedMeterIsCriticalLoad = row[70]
        ProvidedElectricMeterForm = row[71]
        ProvidedElectricMeterVoltage = row[72]
        ProvidedElectricMeterPhase = row[73]
        ProvidedElectricMeterClass = row[74]
        ProvidedElectricMeterTestAmps = row[75]
        ProvidedElectricMeterWires = row[76]
        ProvidedElectricMeterConstant = row[77]
        ProvidedElectricMeterUseCode = row[78]
        ReadtypeCode1 = row[79]
        ReadtypeCode2 = row[80]
        ReadtypeCode3 = row[81]
        ReadtypeCode4 = row[82]
        ReadtypeCode5 = row[83]
        ReadtypeCode6 = row[84]
        ReadtypeCode7 = row[85]
        ReadtypeCode8 = row[86]
        ReadtypeCode9 = row[87]
        ProvidedEndpointID = row[88]
        ProvidedEndpointType = row[89]
        ProvidedLeakSensorID = row[90]
        ProvidedOtherInformation1 = row[91]
        ProvidedOtherInformation2 = row[92]
        ProvidedOtherInformation3 = row[93]
        ProvidedOtherInformation4 = row[94]
        ProvidedOtherInformation5 = row[95]
        ProvidedOtherInformation6 = row[96]
        ProvidedOtherInformation7 = row[97]
        ProvidedOtherInformation8 = row[98]
        ProvidedOtherInformation9 = row[99]
        ProvidedOtherInformation10 = row[100]
        count += 1

        print ('\nFacilityID = {}'.format(ProvidedServicePoint))
        print ('Customer = {}'.format(Customername))
        print ('Provided Meter Size = {}'.format(ProvidedMeterSizeCode))
        getSvcXY(ProvidedServicePoint)
        print (count)

        # Randomize Work Type
        test = random.randint(0,1)
        if custom_ouput == 0:
            if ProvidedWorkType == 'MC' and ProvidedMeterSizeCode >= 3:
                if test == 1:
                    ProvidedWorkType = 'MC'
                else:
                    ProvidedWorkType = 'ME'
                    #raw_input("Press Enter to continue...")

        print ('Work Type: {}'.format(ProvidedWorkType))

        if happy_path_date == 1:

            timehack = datetime.now()
            time_test = timehack.strftime('%m')

            # Begin happy path install dates:
            if Cycle == '1':
                if time_test in ['01', '02']:
                    start = '01 07 2020 00 00 00'
                    end = '02 02 2020 00 00 00'
                elif time_test in ['03', '04']:
                    start = '03 10 2020 00 00 00'
                    end = '04 05 2020 00 00 00'
                elif time_test in ['05', '06']:
                    start = '05 05 2020 00 00 00'
                    end = '05 31 2020 00 00 00'
                elif time_test in ['07', '08']:
                    start = '07 08 2020 00 00 00'
                    end = '08 02 2020 00 00 00'
                elif time_test in ['08', '09']:
                    start = '09 08 2020 00 00 00'
                    end = '10 04 2020 00 00 00'
                elif time_test in ['10', '11']:
                    start = '10 08 2020 00 00 00'
                    end = '11 03 2020 00 00 00'
                elif time_test in ['12']:
                    start = '11 03 2020 00 00 00'
                    end = '11 29 2020 00 00 00'
            elif Cycle == '2':
                if time_test in ['01', '02']:
                    start = '01 14 2020 00 00 00'
                    end = '02 09 2020 00 00 00'
                elif time_test in ['03', '04']:
                    start = '03 17 2020 00 00 00'
                    end = '04 12 2020 00 00 00'
                elif time_test in ['05', '06']:
                    start = '05 12 2020 00 00 00'
                    end = '06 07 2020 00 00 00'
                elif time_test in ['07', '08']:
                    start = '07 14 2020 00 00 00'
                    end = '08 09 2020 00 00 00'
                elif time_test in ['08', '09']:
                    start = '09 15 2020 00 00 00'
                    end = '10 11 2020 00 00 00'
                elif time_test in ['10', '11']:
                    start = '10 15 2020 00 00 00'
                    end = '11 10 2020 00 00 00'
                elif time_test in ['12']:
                    start = '11 10 2020 00 00 00'
                    end = '12 06 2020 00 00 00'
            elif Cycle == '3':
                if time_test in ['01', '02']:
                    start = '01 21 2020 00 00 00'
                    end = '02 16 2020 00 00 00'
                elif time_test in ['03', '04']:
                    start = '03 24 2020 00 00 00'
                    end = '04 19 2020 00 00 00'
                elif time_test in ['05', '06']:
                    start = '05 19 2020 00 00 00'
                    end = '06 14 2020 00 00 00'
                elif time_test in ['07', '08']:
                    start = '07 21 2020 00 00 00'
                    end = '08 16 2020 00 00 00'
                elif time_test in ['08', '09']:
                    start = '08 27 2020 00 00 00'
                    end = '09 22 2020 00 00 00'
                elif time_test in ['10', '11']:
                    start = '09 22 2020 00 00 00'
                    end = '10 18 2020 00 00 00'
                elif time_test in ['12']:
                    start = '11 17 2020 00 00 00'
                    end = '12 13 2020 00 00 00'
            elif Cycle == '4':
                if time_test in ['01', '02']:
                    start = '01 28 2020 00 00 00'
                    end = '02 23 2020 00 00 00'
                elif time_test in ['03', '04']:
                    start = '03 31 2020 00 00 00'
                    end = '04 26 2020 00 00 00'
                elif time_test in ['05', '06']:
                    start = '05 26 2020 00 00 00'
                    end = '06 21 2020 00 00 00'
                elif time_test in ['07', '08']:
                    start = '07 28 2020 00 00 00'
                    end = '08 23 2020 00 00 00'
                elif time_test in ['08', '09']:
                    start = '09 03 2020 00 00 00'
                    end = '09 29 2020 00 00 00'
                elif time_test in ['10', '11']:
                    start = '09 29 2020 00 00 00'
                    end = '10 25 2020 00 00 00'
                elif time_test in ['12']:
                    start = '11 24 2020 00 00 00'
                    end = '12 20 2020 00 00 00'
            elif Cycle == '5':
                if time_test in ['01', '02']:
                    start = '02 04 2020 00 00 00'
                    end = '03 01 2020 00 00 00'
                elif time_test in ['03', '04']:
                    start = '04 07 2020 00 00 00'
                    end = '05 03 2020 00 00 00'
                elif time_test in ['05', '06' , '07']:
                    start = '06 09 2020 00 00 00'
                    end = '07 05 2020 00 00 00'
                elif time_test in ['08']:
                    start = '08 04 2020 00 00 00'
                    end = '08 30 2020 00 00 00'
                elif time_test in ['09']:
                    start = '09 03 2020 00 00 00'
                    end = '09 29 2020 00 00 00'
                elif time_test in ['10']:
                    start = '09 29 2020 00 00 00'
                    end = '10 25 2020 00 00 00'
                elif time_test in ['11']:
                    start = '11 05 2020 00 00 00'
                    end = '12 01 2020 00 00 00'
                elif time_test in ['12']:
                    start = '12 01 2020 00 00 00'
                    end = '12 27 2020 00 00 00'
            elif Cycle == '6':
                if time_test in ['01', '02']:
                    start = '02 11 2020 00 00 00'
                    end = '03 08 2020 00 00 00'
                elif time_test in ['03', '04', '05']:
                    start = '04 14 2020 00 00 00'
                    end = '05 10 2020 00 00 00'
                elif time_test in ['06' , '07']:
                    start = '06 16 2020 00 00 00'
                    end = '07 12 2020 00 00 00'
                elif time_test in ['08']:
                    start = '08 11 2020 00 00 00'
                    end = '09 06 2020 00 00 00'
                elif time_test in ['09']:
                    start = '09 17 2020 00 00 00'
                    end = '10 13 2020 00 00 00'
                elif time_test in ['10']:
                    start = '10 13 2020 00 00 00'
                    end = '11 08 2020 00 00 00'
                elif time_test in ['11']:
                    start = '11 12 2020 00 00 00'
                    end = '12 08 2020 00 00 00'
                elif time_test in ['12']:
                    start = '12 03 2020 00 00 00'
                    end = '01 03 2021 00 00 00'
            elif Cycle == '7':
                if time_test in ['01', '02', '03']:
                    start = '02 18 2020 00 00 00'
                    end = '03 15 2020 00 00 00'
                elif time_test in ['04', '05']:
                    start = '04 21 2020 00 00 00'
                    end = '05 17 2020 00 00 00'
                elif time_test in ['06' , '07']:
                    start = '06 23 2020 00 00 00'
                    end = '07 19 2020 00 00 00'
                elif time_test in ['08']:
                    start = '08 18 2020 00 00 00'
                    end = '09 13 2020 00 00 00'
                elif time_test in ['09']:
                    start = '09 24 2020 00 00 00'
                    end = '10 20 2020 00 00 00'
                elif time_test in ['10']:
                    start = '10 20 2020 00 00 00'
                    end = '11 15 2020 00 00 00'
                elif time_test in ['11']:
                    start = '11 19 2020 00 00 00'
                    end = '12 15 2020 00 00 00'
                elif time_test in ['12']:
                    start = '12 15 2020 00 00 00'
                    end = '01 10 2021 00 00 00'
            elif Cycle == '8':
                if time_test in ['01', '02', '03']:
                    start = '02 25 2020 00 00 00'
                    end = '03 22 2020 00 00 00'
                elif time_test in ['04', '05']:
                    start = '04 28 2020 00 00 00'
                    end = '05 24 2020 00 00 00'
                elif time_test in ['06' , '07']:
                    start = '06 30 2020 00 00 00'
                    end = '07 26 2020 00 00 00'
                elif time_test in ['08', '09']:
                    start = '08 25 2020 00 00 00'
                    end = '09 20 2020 00 00 00'
                elif time_test in ['10']:
                    start = '10 01 2020 00 00 00'
                    end = '10 27 2020 00 00 00'
                elif time_test in ['11']:
                    start = '10 27 2020 00 00 00'
                    end = '11 22 2020 00 00 00'
                elif time_test in ['12']:
                    start = '11 26  2020 00 00 00'
                    end = '12 22 2020 00 00 00'

            WorkEndDateTime = str_time_prop(start, end, '%m %d %Y %H %M %S', random.random())

        else:
            timehack = datetime.now()
            WorkEndDateTime = timehack.strftime('%m %d %Y %H %M %S')

        WorkEndDateTime = WorkEndDateTime.replace(' ', '')     
        
        FSR = str(random.randint(1,99999999999999999999))
        FSR = FSR.zfill(20)

        if ProvidedLastbillingReading is None:
                ProvidedLastbillingReading = '1'
                ProvidedLastbillingReading = ProvidedLastbillingReading.zfill(int(ProvidedMeterNumberOfDials)-1)

        if ProvidedHighLimitReading is None:
                ProvidedHighLimitReading = '9'
                ProvidedHighLimitReading = ProvidedHighLimitReading.zfill(int(ProvidedMeterNumberOfDials)-1)
                ProvidedHighLimitReading = ProvidedHighLimitReading.replace('0','9')
            
        FoundMeterReading =  random.randint(int(ProvidedLastbillingReading), int(ProvidedHighLimitReading))

        test = random.randint(7,8)

        if ProvidedWorkType in ['MC', 'ME']:
            if ProvidedMeterSizeCode in [3, 4, 6, 8, 10] and ProvidedMeterManufacturer <> 'Sensus':
                NewMeterMake = 'Sensus'
                ComboText = string.ascii_uppercase + string.digits
                NewMeterNumber = ''.join(random.choice(ComboText) for i in range(test))
            elif ProvidedMeterSizeCode in [.625, .75, 1, 1.5, 2] and ProvidedMeterManufacturer <> 'Sensus':
                NewMeterMake = 'Kamstrup'
                ComboText = string.ascii_uppercase + string.digits
                NewMeterNumber = ''.join(random.choice(ComboText) for i in range(test))
            else:
                NewMeterMake = ProvidedMeterManufacturer
                ComboText = string.ascii_uppercase + string.digits
                NewMeterNumber = ''.join(random.choice(ComboText) for i in range(test))
        else:
            NewMeterMake = ''
            NewMeterNumber = ''

        if ProvidedWorkType in ['MC', 'ME']:
            NewMeterReading = random.randint(0,99)
        else:
            NewMeterReading = ''

        if ProvidedWorkType in ['MC', 'ME']:
            #if NewMeterMake == 'Kamstrup':
            #    NewMeterDials = '4'
            #elif NewMeterMake == 'Sensus' and ProvidedMeterSizeCode in [1.5, 2, 3]:
            #    NewMeterDials = '5'
            #elif NewMeterMake == 'Sensus' and ProvidedMeterSizeCode in [4, 6, 8, 10]:
            #    NewMeterDials = '6'
            #else:
            #    NewMeterDials = ''

            NewMeterDials = '{}'.format(random.randint(0,9))

        else:
            NewMeterDials = ''

        if ProvidedWorkType in ['MC', 'ME']:
            NewMeterSizeCode = ProvidedMeterSizeCode
        else:
            NewMeterSizeCode = ''

        if ProvidedWorkType in ['MC', 'EI']:
            NewEndPointType = '27'
            NewEndPointID = str(random.randint(0,4294967295)).zfill(10)

        else:
            NewEndPointType = ''
            NewEndPointID = ''

        dop_dec = random.random()
        dop_dec = round(dop_dec,1)
        DOP = random.randint(1,25)
        DOP = DOP + dop_dec

        hdop_dec = random.random()
        hdop_dec = round(hdop_dec,1)
        HDOP = random.randint(1,25)
        HDOP = HDOP + hdop_dec

        vdop_dec = random.random()
        vdop_dec = round(vdop_dec,1)
        VDOP = random.randint(1,25)
        VDOP = VDOP + vdop_dec

        alt_dec = random.random()
        alt_dec = round(alt_dec,1)
        altitude = random.randint(115,1750)
        altitude = altitude + alt_dec

        ALQ1_seed = random.randint(0,4)
        if ALQ1_seed == 0:
            #ALQ1 = 'No (Default)'  # No used to the old validation rule
            ALQ1 = 'No' 
        elif ALQ1_seed == 1:
            ALQ1 = 'Yes - 1118-18'
        elif ALQ1_seed == 2:            
            ALQ1 = 'Yes - 1324-18'
        elif ALQ1_seed == 3:
            ALQ1 = 'Yes - 1527-18'
        elif ALQ1_seed == 4:
            ALQ1 = 'Yes - 1730-18'

        ALQ2_seed = random.randint(1,8)

        if ALQ1_seed == 0:
            ALQ2 = 'No'
        elif ALQ2_seed == 1:
            ALQ2 = 'Yes - 1118'
        elif ALQ2_seed == 2:
            ALQ2 = 'Yes - 1324'
        elif ALQ2_seed == 3:
            ALQ2 = 'Yes - 1527'
        elif ALQ2_seed == 4:
            ALQ2 = 'Yes - 1730'
        elif ALQ2_seed == 5:
            ALQ2 = 'Yes - 1420 Castle'
        elif ALQ2_seed == 6:
            ALQ2 = 'Yes - FL09'
        elif ALQ2_seed == 7:
            ALQ2 = 'Yes - FL12'
        elif ALQ2_seed == 8:
            ALQ2 = 'Yes - FLX09'

        ALQ3_seed = random.randint(0,1)
        if ALQ3_seed == 0:
            ALQ3 = 'No'
        else:
            ALQ3 = 'Yes'

        ALQ4_seed = random.randint(0,1)
        if ALQ4_seed == 0:
            ALQ4 = 'No'
        else:
            ALQ4 = 'Yes'

        ALQ5_seed = random.randint(0,1)
        if ALQ5_seed == 0:
            ALQ5 = 'No'
        else:
            ALQ5 = 'Yes'

        ALQ6_seed = random.randint(0,1)
        if ALQ6_seed == 0:
            ALQ6 = 'No'
        else:
            ALQ6 = 'Yes'

        ALQ7_seed = random.randint(0,1)
        if ALQ7_seed == 0:
            ALQ7 = 'No'
        else:
            ALQ7 = 'Yes'

        ALQ8_seed = random.randint(0,1)
        if ALQ8_seed == 0:
            ALQ8 = 'No'
        else:
            ALQ8 = 'Yes'

        ALQ9_seed = random.randint(0,4)
        if ProvidedWorkType in ['MC', 'EI']:
            if ALQ9_seed == 0:
                ALQ9 = 'Through the Lid'
            elif ALQ9_seed == 1:
                ALQ9 = 'Rod Mount with antenna'
            elif ALQ9_seed == 2:
                ALQ9 = 'Wall Mount'
            elif ALQ9_seed == 3:
                ALQ9 = 'Pipe Mount'
            elif ALQ9_seed == 4:
                ALQ9 = 'Direct Mount'

            if ALQ9_seed == 1:
                ALQ10 = 'Yes'
            else:
                ALQ10 = 'No'
        else:
            ALQ9 = 'N/A'
            ALQ10 = 'No'

        #Comment = 'Installed {}'.format(NewMeterMake)
        Comment = 'Installed'
        
        MarketType = '\"{}\"'.format(MarketType)
        CompletedWorkType = '\"{}\"'.format(ProvidedWorkType)        
        WorkEndDateTime = '\"{}\"'.format(WorkEndDateTime)
        BusinessUnit = '\"{}\"'.format(BusinessUnit)
        AccountNumber =  '\"{}\"'.format(AccountNumber)
        PremiseNumber =  '\"{}\"'.format(PremiseNumber)
        WorkOrderNumber = '\"{}\"'.format(WorkOrderNumber)
        ProvidedMeterNumber = '\"{}\"'.format(ProvidedMeterNumber)
        ProvidedPassThrough = '\"{}\"'.format(ProvidedPassThrough)
        FSR = '\"{}\"'.format(FSR)
        FoundMeterManufacturer = '\"{}\"'.format(ProvidedMeterManufacturer)
        FoundMeterNumber = '{}'.format(ProvidedMeterNumber)
        FoundMeterReading = '\"{}\"'.format(FoundMeterReading)
        FoundMeterDials = '\"{}\"'.format(ProvidedMeterNumberOfDials)
        FoundMeterSizeCode = '\"{}\"'.format(ProvidedMeterSizeCode)
        FoundMeterLocationCode = '\"\"'
        NewMeterManufacturer = '\"{}\"'.format(NewMeterMake)
        NewMeterNumber = '\"{}\"'.format(NewMeterNumber)
        NewMeterReading = '\"{}\"'.format(NewMeterReading)
        NewMeterDials = '\"{}\"'.format(NewMeterDials)
        NewMeterSizeCode = '\"{}\"'.format(NewMeterSizeCode)
        MeterNumMismatch = '\"\"'
        HLMeterReadingIndicator = '\"\"'
        MeterDialMismatchIndicator = '\"\"'
        NewEndPointType = '\"{}\"'.format(NewEndPointType)
        NewEndPointID = '\"{}\"'.format(NewEndPointID)

        # Get Coords
        getSvcXY(WorkOrderNumber)

        FoundLatitude = '\"{}\"'.format(round(coord_y,6))
        FoundLongitude = '\"{}\"'.format(round(coord_x,6))
        FoundGPSDOP = '\"{}\"'.format(DOP)
        FoundGPSHDOP = '\"{}\"'.format(HDOP)
        FoundGPSVDOP = '\"{}\"'.format(VDOP)
        FoundAltitude = '\"{}\"'.format(altitude)
        FoundOtherAMRID = '\"\"'
        OtherAMRMismatchID = '\"\"'
        InstallerCommentCode = '\"\"'
        ReturntoUTILReason = '\"\"'
        Comment = '\"{}\"'.format(Comment)
        ProvidedRegisterID = '\"\"'
        FoundRegisterID = '\"\"'
        FoundWaterMeterPipeSize = '\"\"'
        ProvidedWMeterRegisterType = '\"S\"'
        FoundMeterHasRemoteDevice = '\"\"'
        FoundMeterRemoteRegisterReading = '\"\"'
        MeterReadingRemoteReadingDelta = '\"\"'
        NewRegisterId = '\"\"'
        NewLeakSensorId = '\"\"'
        New200WEndpointPortID = '\"\"'
        NewWaterMeterPipeSize = '\"\"'
        RegisterIDMismatchIndicator = '\"\"'
        FoundGasMeterDriveRate = '\"\"'
        GasMeterDriveMismatchIndicator = '\"\"'
        FoundGasMeterIs2PSIg = '\"\"'
        FoundGasMeterIsPressureCompensated = '\"\"'
        FoundMeterPressureCompensation = '\"\"'
        FoundCorrectionID = '\"\"'
        CorrectorIDMismatchIndicator = '\"\"'
        FoundMeterHasRemoteDevice = '\"\"'
        FoundMeterRemoteIndexReading = '\"\"'
        MeterIndexReadingRemoteIndexReadingDelta = '\"\"'
        FoundMeterCorrosionCheck = '\"\"'
        ReadTypeCode1 = '\"\"'
        ReadTypeCode2 = '\"\"'
        FoundMeterReading2 = '\"\"'
        ReadTypeCode3 = '\"\"'
        FoundMeterReading3 = '\"\"'
        ReadTypeCode4 = '\"\"'
        FoundMeterReading4 = '\"\"'
        ReadTypeCode5 = '\"\"'
        FoundMeterReading5 = '\"\"'
        ReadTypeCode6 = '\"\"'
        FoundMeterReading6 = '\"\"'
        ReadTypeCode7 = '\"\"'
        FoundMeterReading7 = '\"\"'
        ReadTypeCode8 = '\"\"'
        FoundMeterReading8 = '\"\"'
        ReadTypeCode9 = '\"\"'
        FoundMeterReading9 = '\"\"'
        FoundElectricMeterConstant = '\"\"'
        FoundEndpointID = '\"\"'
        EndpointIDMismatchIndicator = '\"\"'
        FoundEndpointReading = '\"\"'
        FoundEndpointReading2 = '\"\"'
        FoundEndpointReading3 = '\"\"'
        MeterReadingEndpointReadingDelta = '\"\"'
        FoundEndpointReadStatus = '\"\"'
        FoundEndpointParameterProblem = '\"\"'
        FoundLeakSensorID = '\"\"'
        LeadSensorIDMismatch = '\"\"'
        AFQ1 = '\"\"'
        AFQ2 = '\"\"'
        AFQ3 = '\"\"'
        AFQ4 = '\"\"'
        AFQ5 = '\"\"'
        AFQ6 = '\"\"'
        AFQ7 = '\"\"'
        AFQ8 = '\"\"'
        AFQ9 = '\"\"'
        AFQ10 = '\"\"'
        ALQ1 = '\"{}\"'.format(ALQ1)
        ALQ2 = '\"{}\"'.format(ALQ2)
        ALQ3 = '\"{}\"'.format(ALQ3)
        ALQ4 = '\"{}\"'.format(ALQ4)
        ALQ5 = '\"{}\"'.format(ALQ5)
        ALQ6 = '\"{}\"'.format(ALQ6)
        ALQ7 = '\"{}\"'.format(ALQ7)
        ALQ8 = '\"{}\"'.format(ALQ8)
        ALQ9 = '\"{}\"'.format(ALQ9)
        ALQ10 = '\"{}\"'.format(ALQ10)
        
        #write out to ToHost csv
        if not os.path.isfile(ToHostCsv):
            csvFile = open(ToHostCsv, 'wb')
            try:
                writer = csv.writer(csvFile, quotechar = "'")
                writer.writerow(('\"Market Type\"','\"Completed Work Type\"','\"Work End Date Time\"','\"Business Unit\"','\"Account Number\"','\"Provided Premise Number\"'
                                 ,'\"Work Order Number\"','\"Provided Meter Number\"','\"Provided Pass Through\"','\"FSR\"','\"Found Meter Manufacturer\"','\"Found Meter Number\"'
                                 ,'\"Found Meter Reading\"','\"Found Meter Number of Dials\"','\"Found Meter Size Code\"','\"Found Meter Location Code\"','\"New Meter Manufacturer\"'
                                 ,'\"New Meter Number\"','\"New Meter Reading\"','\"New Meter Number of Dials\"','\"New Meter Size Code\"','\"Meter Number Mismatch Indicator\"'
                                 ,'\"High/Low Meter Reading Indicator\"','\"Meter Dials Mismatch Indicator\"','\"New Endpoint Type\"','\"New Endpoint ID\"','\"Found Latitude\"'
                                 ,'\"Found Longitude\"','\"Found GPS Position Dilution of Precision\"','\"Found GPS Horizontal Dilution of Precision\"','\"Found GPS Vertical Dilution of Precision\"'
                                 ,'\"Found Altitude\"','\"Found Other AMR Device ID\"','\"Other AMR Device Id Mismatch\"','\"Installer Comment Code\"','\"Return To Utility Reason Code\"'
                                 ,'\"Comments\"','\"Provided Register Id\"','\"Found Register Id\"','\"Found Water Meter Pipe Size\"','\"Provided Water Meter Register Type\"'
                                 ,'\"Found Meter Has Remote Device\"','\"Found Meter Remote Register Reading\"','\"Meter Reading Remote Reading Delta\"','\"New Register Id\"'
                                 ,'\"New Leak Sensor Id\"','\"New 200W Endpoint Port ID\"','\"New Water Meter Pipe Size\"','\"Register Id Mismatch Indicator\"','\"Found Gas Meter Drive Rate\"'
                                 ,'\"Gas Meter Drive Mismatch Indicator\"','\"Found Gas Meter Is 2 Psig\"','\"Found Gas Meter Is Pressure Compensated\"','\"Found Meter Pressure Compensation\"'
                                 ,'\"Found Corrector ID\"','\"Corrector ID Mismatch Indicator\"','\"Found Meter Has Remote Device\"','\"Found Meter Remote Index Reading\"'
                                 ,'\"Meter Index Reading and Remote Index Reading Delta\"','\"Found Meter Corrosion Check\"','\"Read Type Code 1\"','\"Read Type Code 2\"'
                                 ,'\"Found Meter Reading 2\"','\"Read Type Code 3\"','\"Found Meter Reading 3\"','\"Read Type Code 4\"','\"Found Meter Reading 4\"'
                                 ,'\"Read Type Code 5\"','\"Found Meter Reading 5\"','\"Read Type Code 6\"','\"Found Meter Reading 6\"','\"Read Type Code 7\"','\"Found Meter Reading 7\"'
                                 ,'\"Read Type Code 8\"','\"Found Meter Reading 8\"','\"Read Type Code 9\"','\"Found Meter Reading 9\"','\"Found Electric Meter Constant\"','\"Found Endpoint ID\"'
                                 ,'\"Endpoint Id Mismatch Indicator\"','\"Found Endpoint Reading\"','\"Found Endpoint Reading 2\"','\"Found Endpoint Reading 3\"','\"Meter Reading Endpoint Reading Delta\"'
                                 ,'\"Found Endpoint Read Status\"','\"Found Endpoint Parameter Problem\"','\"Found Leak Sensor ID\"','\"Leak Sensor Id Mismatch\"','\"As Found Question 1\"'
                                 ,'\"As Found Question 2\"','\"As Found Question 3\"','\"As Found Question 4\"','\"As Found Question 5\"','\"As Found Question 6\"','\"As Found Question 7\"'
                                 ,'\"As Found Question 8\"','\"As Found Question 9\"','\"As Found Question 10\"','\"As Left Question 1\"','\"As Left Question 2\"','\"As Left Question 3\"'
                                 ,'\"As Left Question 4\"','\"As Left Question 5\"','\"As Left Question 6\"','\"As Left Question 7\"','\"As Left Question 8\"','\"As Left Question 9\"'
                                 ,'\"As Left Question 10\"'))
                writer.writerow((MarketType, CompletedWorkType, WorkEndDateTime, BusinessUnit, AccountNumber, PremiseNumber, WorkOrderNumber, ProvidedMeterNumber,
                                 ProvidedPassThrough, FSR, FoundMeterManufacturer, FoundMeterNumber, FoundMeterReading, FoundMeterDials, FoundMeterSizeCode, FoundMeterLocationCode,
                                NewMeterManufacturer, NewMeterNumber, NewMeterReading, NewMeterDials, NewMeterSizeCode, MeterNumMismatch, HLMeterReadingIndicator,
                                MeterDialMismatchIndicator, NewEndPointType, NewEndPointID, FoundLatitude, FoundLongitude, FoundGPSDOP, FoundGPSHDOP, FoundGPSVDOP,
                                FoundAltitude, FoundOtherAMRID, OtherAMRMismatchID, InstallerCommentCode, ReturntoUTILReason, Comment, ProvidedRegisterID, FoundRegisterID,
                                FoundWaterMeterPipeSize, ProvidedWMeterRegisterType, FoundMeterHasRemoteDevice, FoundMeterRemoteRegisterReading, MeterReadingRemoteReadingDelta,
                               NewRegisterId, NewLeakSensorId, New200WEndpointPortID, NewWaterMeterPipeSize, RegisterIDMismatchIndicator, FoundGasMeterDriveRate,
                               GasMeterDriveMismatchIndicator, FoundGasMeterIs2PSIg, FoundGasMeterIsPressureCompensated, FoundMeterPressureCompensation, FoundCorrectionID, 
                               CorrectorIDMismatchIndicator, FoundMeterHasRemoteDevice, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta,
                               FoundMeterCorrosionCheck, ReadTypeCode1, ReadTypeCode2, FoundMeterReading2, ReadTypeCode3, FoundMeterReading3, ReadTypeCode4, 
                               FoundMeterReading4, ReadTypeCode5, FoundMeterReading5, ReadTypeCode6, FoundMeterReading6, ReadTypeCode7, FoundMeterReading7, ReadTypeCode8,
                               FoundMeterReading8, ReadTypeCode9, FoundMeterReading9, FoundElectricMeterConstant, FoundEndpointID, EndpointIDMismatchIndicator, FoundEndpointReading,
                               FoundEndpointReading2, FoundEndpointReading3, MeterReadingEndpointReadingDelta, FoundEndpointReadStatus, FoundEndpointParameterProblem, FoundLeakSensorID,
                               LeadSensorIDMismatch, AFQ1, AFQ2, AFQ3, AFQ4, AFQ5, AFQ6, AFQ7, AFQ8, AFQ9, AFQ10, ALQ1, ALQ2, ALQ3, ALQ4, ALQ5, ALQ6, ALQ7, ALQ8, ALQ9, ALQ10))
            except:
                print "error writing first row of csv"
        else:
            csvFile = open(ToHostCsv, 'ab')
            try:
                writer = csv.writer(csvFile, quotechar = "'")
                writer.writerow((MarketType, CompletedWorkType, WorkEndDateTime, BusinessUnit, AccountNumber, PremiseNumber, WorkOrderNumber, ProvidedMeterNumber,
                                 ProvidedPassThrough, FSR, FoundMeterManufacturer, FoundMeterNumber, FoundMeterReading, FoundMeterDials, FoundMeterSizeCode, FoundMeterLocationCode,
                                NewMeterManufacturer, NewMeterNumber, NewMeterReading, NewMeterDials, NewMeterSizeCode, MeterNumMismatch, HLMeterReadingIndicator,
                                MeterDialMismatchIndicator, NewEndPointType, NewEndPointID, FoundLatitude, FoundLongitude, FoundGPSDOP, FoundGPSHDOP, FoundGPSVDOP,
                                FoundAltitude, FoundOtherAMRID, OtherAMRMismatchID, InstallerCommentCode, ReturntoUTILReason, Comment, ProvidedRegisterID, FoundRegisterID,
                                FoundWaterMeterPipeSize, ProvidedWMeterRegisterType, FoundMeterHasRemoteDevice, FoundMeterRemoteRegisterReading, MeterReadingRemoteReadingDelta,
                               NewRegisterId, NewLeakSensorId, New200WEndpointPortID, NewWaterMeterPipeSize, RegisterIDMismatchIndicator, FoundGasMeterDriveRate,
                               GasMeterDriveMismatchIndicator, FoundGasMeterIs2PSIg, FoundGasMeterIsPressureCompensated, FoundMeterPressureCompensation, FoundCorrectionID, 
                               CorrectorIDMismatchIndicator, FoundMeterHasRemoteDevice, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta,
                               FoundMeterCorrosionCheck, ReadTypeCode1, ReadTypeCode2, FoundMeterReading2, ReadTypeCode3, FoundMeterReading3, ReadTypeCode4, 
                               FoundMeterReading4, ReadTypeCode5, FoundMeterReading5, ReadTypeCode6, FoundMeterReading6, ReadTypeCode7, FoundMeterReading7, ReadTypeCode8,
                               FoundMeterReading8, ReadTypeCode9, FoundMeterReading9, FoundElectricMeterConstant, FoundEndpointID, EndpointIDMismatchIndicator, FoundEndpointReading,
                               FoundEndpointReading2, FoundEndpointReading3, MeterReadingEndpointReadingDelta, FoundEndpointReadStatus, FoundEndpointParameterProblem, FoundLeakSensorID,
                               LeadSensorIDMismatch, AFQ1, AFQ2, AFQ3, AFQ4, AFQ5, AFQ6, AFQ7, AFQ8, AFQ9, AFQ10, ALQ1, ALQ2, ALQ3, ALQ4, ALQ5, ALQ6, ALQ7, ALQ8, ALQ9, ALQ10))
            except Exception as e:
                print "error writing to csv"
                print e

        csvFile.close()

        ## Create ASNFile
        ##write out to ToHost csv

        #serial_number_a = NewMeterNumber
        #security_leval_a = '\"3\"'
        #SKTF_a = '\"0\"'
        #stock_number_b = '\"\"'
        #serial_number_b = '\"\"'
        #security_level_b = '\"\"'
        #SKTF_b = '\"\"'
        #RMA_Number = '\"\"'

        #if ProvidedWorkType in ['MC', 'ME']:              
        #    if not os.path.isfile(ASNCsv):
        #        csvFile = open(ASNCsv, 'wb')
        #        try:
        #            writer = csv.writer(csvFile, quotechar = "'")
        #            writer.writerow(('\"Shipment Number\"','\"Ship Date\"','\"Physical Location\"','\"Pallet Number\"','\"Box Number\"','\"Stock Number A\"','\"Serial Number A\"',
        #                             '\"Security Level A\"','\"SKTF A\"','\"Stock Number B\"','\"Serial Number B\"','\"Security Level B\"','\"SKTF B\"',
        #                             '\"RMA Number\"'))
        #            writer.writerow((shipment_number, shipment_date, physical_location, pallet_number, box_number, stock_number_a, serial_number_a, security_leval_a,
        #                             SKTF_a, stock_number_b, serial_number_b, security_level_b, SKTF_b, RMA_Number))
        #        except:
        #            print "error writing first row of csv"
        #    else:
        #        csvFile = open(ASNCsv, 'ab')
        #        try:
        #            writer = csv.writer(csvFile, quotechar = "'")
        #            writer.writerow((shipment_number, shipment_date, physical_location, pallet_number, box_number, stock_number_a, serial_number_a, security_leval_a,
        #                             SKTF_a, stock_number_b, serial_number_b, security_level_b, SKTF_b, RMA_Number))
        #        except Exception as e:
        #            print "error writing to csv"
        #            print e

        #    csvFile.close()


        # Write to Database

        #Prep Data
        MarketType = 'NULL' if MarketType == '\"\"' else MarketType.replace('\"', '\'')
        CompletedWorkType = 'NULL' if CompletedWorkType == '\"\"' else CompletedWorkType.replace('\"', '\'')
        WorkEndDateTime = 'NULL' if WorkEndDateTime == '\"\"' else WorkEndDateTime.replace('\"', '\'')
        BusinessUnit = 'NULL' if BusinessUnit == '\"\"' else BusinessUnit.replace('\"', '\'')
        AccountNumber =  'NULL' if AccountNumber == '\"\"' else AccountNumber.replace('\"', '\'')
        PremiseNumber =  'NULL' if PremiseNumber == '\"\"' else PremiseNumber.replace('\"', '\'')
        WorkOrderNumber = 'NULL' if WorkOrderNumber == '\"\"' else WorkOrderNumber.replace('\"', '\'')
        ProvidedMeterNumber = 'NULL' if ProvidedMeterNumber == '\"\"' else ProvidedMeterNumber.replace('\"', '\'')
        ProvidedPassThrough = 'NULL' if ProvidedPassThrough == '\"\"' else ProvidedPassThrough.replace('\"', '\'')
        FSR = 'NULL' if FSR == '\"\"' else FSR.replace('\"', '\'')
        FoundMeterManufacturer = 'NULL' if FoundMeterManufacturer == '\"\"' else FoundMeterManufacturer.replace('\"', '\'')
        FoundMeterNumber = 'NULL' if FoundMeterNumber == '\"\"' else FoundMeterNumber.replace('\"', '\'')
        FoundMeterReading = 'NULL' if FoundMeterReading == '\"\"' else FoundMeterReading.replace('\"', '\'')
        FoundMeterDials = 'NULL' if FoundMeterDials == '\"\"' else FoundMeterDials.replace('\"', '\'')
        FoundMeterSizeCode = 'NULL' if FoundMeterSizeCode == '\"\"' else FoundMeterSizeCode.replace('\"', '\'')
        FoundMeterLocationCode = 'NULL' if FoundMeterLocationCode == '\"\"' else FoundMeterLocationCode.replace('\"', '\'')
        NewMeterManufacturer = 'NULL' if NewMeterManufacturer == '\"\"' else NewMeterManufacturer.replace('\"', '\'')
        NewMeterNumber = 'NULL' if NewMeterNumber == '\"\"' else NewMeterNumber.replace('\"', '\'')
        NewMeterReading = 'NULL' if NewMeterReading == '\"\"' else NewMeterReading.replace('\"', '\'')
        NewMeterDials = 'NULL' if NewMeterDials == '\"\"' else NewMeterDials.replace('\"', '\'')
        NewMeterSizeCode = 'NULL' if NewMeterSizeCode == '\"\"' else NewMeterSizeCode.replace('\"', '\'')
        MeterNumMismatch = 'NULL' if MeterNumMismatch == '\"\"' else MeterNumMismatch.replace('\"', '\'')
        HLMeterReadingIndicator = 'NULL' if HLMeterReadingIndicator == '\"\"' else HLMeterReadingIndicator.replace('\"', '\'')
        MeterDialMismatchIndicator = 'NULL' if MeterDialMismatchIndicator == '\"\"' else MeterDialMismatchIndicator.replace('\"', '\'')
        NewEndPointType = 'NULL' if NewEndPointType == '\"\"' else NewEndPointType.replace('\"', '\'')
        NewEndPointID = 'NULL' if NewEndPointID == '\"\"' else NewEndPointID.replace('\"', '\'')
        FoundLatitude = 'NULL' if FoundLatitude == '\"\"' else FoundLatitude.replace('\"', '\'')
        FoundLongitude = 'NULL' if FoundLongitude == '\"\"' else FoundLongitude.replace('\"', '\'')
        FoundGPSDOP = 'NULL' if FoundGPSDOP == '\"\"' else FoundGPSDOP.replace('\"', '\'')
        FoundGPSHDOP = 'NULL' if FoundGPSHDOP == '\"\"' else FoundGPSHDOP.replace('\"', '\'')
        FoundGPSVDOP = 'NULL' if FoundGPSVDOP == '\"\"' else FoundGPSVDOP.replace('\"', '\'')
        FoundAltitude = 'NULL' if FoundAltitude == '\"\"' else FoundAltitude.replace('\"', '\'')
        FoundOtherAMRID = 'NULL' if FoundOtherAMRID == '\"\"' else FoundOtherAMRID.replace('\"', '\'')
        OtherAMRMismatchID = 'NULL' if OtherAMRMismatchID == '\"\"' else OtherAMRMismatchID.replace('\"', '\'')
        InstallerCommentCode = 'NULL' if InstallerCommentCode == '\"\"' else InstallerCommentCode.replace('\"', '\'')
        ReturntoUTILReason = 'NULL' if ReturntoUTILReason == '\"\"' else ReturntoUTILReason.replace('\"', '\'')
        Comment = 'NULL' if Comment == '\"\"' else Comment.replace('\"', '\'')
        ProvidedRegisterID = 'NULL' if ProvidedRegisterID == '\"\"' else ProvidedRegisterID.replace('\"', '\'')
        FoundRegisterID = 'NULL' if FoundRegisterID == '\"\"' else FoundRegisterID.replace('\"', '\'')
        FoundWaterMeterPipeSize = 'NULL' if FoundWaterMeterPipeSize == '\"\"' else FoundWaterMeterPipeSize.replace('\"', '\'')
        ProvidedWMeterRegisterType = '\'S\''
        FoundMeterHasRemoteDevice = 'NULL' if FoundMeterHasRemoteDevice == '\"\"' else FoundMeterHasRemoteDevice.replace('\"', '\'')
        FoundMeterRemoteRegisterReading = 'NULL' if FoundMeterRemoteRegisterReading == '\"\"' else FoundMeterRemoteRegisterReading.replace('\"', '\'')
        MeterReadingRemoteReadingDelta = 'NULL' if MeterReadingRemoteReadingDelta == '\"\"' else MeterReadingRemoteReadingDelta.replace('\"', '\'')
        NewRegisterId = 'NULL' if NewRegisterId == '\"\"' else NewRegisterId.replace('\"', '\'')
        NewLeakSensorId = 'NULL' if NewLeakSensorId == '\"\"' else NewLeakSensorId.replace('\"', '\'')
        New200WEndpointPortID = 'NULL' if New200WEndpointPortID == '\"\"' else New200WEndpointPortID.replace('\"', '\'')
        NewWaterMeterPipeSize = 'NULL' if NewWaterMeterPipeSize == '\"\"' else NewWaterMeterPipeSize.replace('\"', '\'')
        RegisterIDMismatchIndicator = 'NULL' if RegisterIDMismatchIndicator == '\"\"' else RegisterIDMismatchIndicator.replace('\"', '\'')
        FoundGasMeterDriveRate = 'NULL' if FoundGasMeterDriveRate == '\"\"' else FoundGasMeterDriveRate.replace('\"', '\'')
        GasMeterDriveMismatchIndicator = 'NULL' if GasMeterDriveMismatchIndicator == '\"\"' else GasMeterDriveMismatchIndicator.replace('\"', '\'')
        FoundGasMeterIs2PSIg = 'NULL' if FoundGasMeterIs2PSIg == '\"\"' else FoundGasMeterIs2PSIg.replace('\"', '\'')
        FoundGasMeterIsPressureCompensated = 'NULL' if FoundGasMeterIsPressureCompensated == '\"\"' else FoundGasMeterIsPressureCompensated.replace('\"', '\'')
        FoundMeterPressureCompensation = 'NULL' if FoundMeterPressureCompensation == '\"\"' else FoundMeterPressureCompensation.replace('\"', '\'')
        FoundCorrectionID = 'NULL' if FoundCorrectionID == '\"\"' else FoundCorrectionID.replace('\"', '\'')
        CorrectorIDMismatchIndicator = 'NULL' if CorrectorIDMismatchIndicator == '\"\"' else CorrectorIDMismatchIndicator.replace('\"', '\'')
        FoundMeterHasRemoteDevice = 'NULL' if FoundMeterHasRemoteDevice == '\"\"' else FoundMeterHasRemoteDevice.replace('\"', '\'')
        FoundMeterRemoteIndexReading = 'NULL' if FoundMeterRemoteIndexReading == '\"\"' else FoundMeterRemoteIndexReading.replace('\"', '\'')
        MeterIndexReadingRemoteIndexReadingDelta = 'NULL' if MeterIndexReadingRemoteIndexReadingDelta == '\"\"' else MeterIndexReadingRemoteIndexReadingDelta.replace('\"', '\'')
        FoundMeterCorrosionCheck = 'NULL' if FoundMeterCorrosionCheck == '\"\"' else FoundMeterCorrosionCheck.replace('\"', '\'')
        ReadTypeCode1 = 'NULL' if ReadTypeCode1 == '\"\"' else ReadTypeCode1.replace('\"', '\'')
        ReadTypeCode2 = 'NULL' if ReadTypeCode2 == '\"\"' else ReadTypeCode2.replace('\"', '\'')
        FoundMeterReading2 = 'NULL' if FoundMeterReading2 == '\"\"' else FoundMeterReading2.replace('\"', '\'')
        ReadTypeCode3 = 'NULL' if ReadTypeCode3 == '\"\"' else ReadTypeCode3.replace('\"', '\'')
        FoundMeterReading3 = 'NULL' if FoundMeterReading3 == '\"\"' else FoundMeterReading3.replace('\"', '\'')
        ReadTypeCode4 = 'NULL' if ReadTypeCode4 == '\"\"' else ReadTypeCode4.replace('\"', '\'')
        FoundMeterReading4 = 'NULL' if FoundMeterReading4 == '\"\"' else FoundMeterReading4.replace('\"', '\'')
        ReadTypeCode5 = 'NULL' if ReadTypeCode5 == '\"\"' else ReadTypeCode5.replace('\"', '\'')
        FoundMeterReading5 = 'NULL' if FoundMeterReading5 == '\"\"' else FoundMeterReading5.replace('\"', '\'')
        ReadTypeCode6 = 'NULL' if ReadTypeCode6 == '\"\"' else ReadTypeCode6.replace('\"', '\'')
        FoundMeterReading6 = 'NULL' if FoundMeterReading6 == '\"\"' else FoundMeterReading6.replace('\"', '\'')
        ReadTypeCode7 = 'NULL' if ReadTypeCode7 == '\"\"' else ReadTypeCode7.replace('\"', '\'')
        FoundMeterReading7 = 'NULL' if FoundMeterReading7 == '\"\"' else FoundMeterReading7.replace('\"', '\'')
        ReadTypeCode8 = 'NULL' if ReadTypeCode8 == '\"\"' else ReadTypeCode8.replace('\"', '\'')
        FoundMeterReading8 = 'NULL' if FoundMeterReading8 == '\"\"' else FoundMeterReading8.replace('\"', '\'')
        ReadTypeCode9 = 'NULL' if ReadTypeCode9 == '\"\"' else ReadTypeCode9.replace('\"', '\'')
        FoundMeterReading9 = 'NULL' if FoundMeterReading9 == '\"\"' else FoundMeterReading9.replace('\"', '\'')
        FoundElectricMeterConstant = 'NULL' if FoundElectricMeterConstant == '\"\"' else FoundElectricMeterConstant.replace('\"', '\'')
        FoundEndpointID = 'NULL' if FoundEndpointID == '\"\"' else FoundEndpointID.replace('\"', '\'')
        EndpointIDMismatchIndicator = 'NULL' if EndpointIDMismatchIndicator == '\"\"' else EndpointIDMismatchIndicator.replace('\"', '\'')
        FoundEndpointReading = 'NULL' if FoundEndpointReading == '\"\"' else FoundEndpointReading.replace('\"', '\'')
        FoundEndpointReading2 = 'NULL' if FoundEndpointReading2 == '\"\"' else FoundEndpointReading2.replace('\"', '\'')
        FoundEndpointReading3 = 'NULL' if FoundEndpointReading3 == '\"\"' else FoundEndpointReading3.replace('\"', '\'')
        MeterReadingEndpointReadingDelta = 'NULL' if MeterReadingEndpointReadingDelta == '\"\"' else MeterReadingEndpointReadingDelta.replace('\"', '\'')
        FoundEndpointReadStatus = 'NULL' if FoundEndpointReadStatus == '\"\"' else FoundEndpointReadStatus.replace('\"', '\'')
        FoundEndpointParameterProblem = 'NULL' if FoundEndpointParameterProblem == '\"\"' else FoundEndpointParameterProblem.replace('\"', '\'')
        FoundLeakSensorID = 'NULL' if FoundLeakSensorID == '\"\"' else FoundLeakSensorID.replace('\"', '\'')
        LeadSensorIDMismatch = 'NULL' if LeadSensorIDMismatch == '\"\"' else LeadSensorIDMismatch.replace('\"', '\'')
        AFQ1 = 'NULL' if AFQ1 == '\"\"' else AFQ1.replace('\"', '\'')
        AFQ2 = 'NULL' if AFQ2 == '\"\"' else AFQ2.replace('\"', '\'')
        AFQ3 = 'NULL' if AFQ3 == '\"\"' else AFQ3.replace('\"', '\'')
        AFQ4 = 'NULL' if AFQ4 == '\"\"' else AFQ4.replace('\"', '\'')
        AFQ5 = 'NULL' if AFQ5 == '\"\"' else AFQ5.replace('\"', '\'')
        AFQ6 = 'NULL' if AFQ6 == '\"\"' else AFQ6.replace('\"', '\'')
        AFQ7 = 'NULL' if AFQ7 == '\"\"' else AFQ7.replace('\"', '\'')
        AFQ8 = 'NULL' if AFQ8 == '\"\"' else AFQ8.replace('\"', '\'')
        AFQ9 = 'NULL' if AFQ9 == '\"\"' else AFQ9.replace('\"', '\'')
        AFQ10 = 'NULL' if AFQ10 == '\"\"' else AFQ10.replace('\"', '\'')
        ALQ1 = 'NULL' if ALQ1 == '\"\"' else ALQ1.replace('\"', '\'')
        ALQ2 = 'NULL' if ALQ2 == '\"\"' else ALQ2.replace('\"', '\'')
        ALQ3 = 'NULL' if ALQ3 == '\"\"' else ALQ3.replace('\"', '\'')
        ALQ4 = 'NULL' if ALQ4 == '\"\"' else ALQ4.replace('\"', '\'')
        ALQ5 = 'NULL' if ALQ5 == '\"\"' else ALQ5.replace('\"', '\'')
        ALQ6 = 'NULL' if ALQ6 == '\"\"' else ALQ6.replace('\"', '\'')
        ALQ7 = 'NULL' if ALQ7 == '\"\"' else ALQ7.replace('\"', '\'')
        ALQ8 = 'NULL' if ALQ8 == '\"\"' else ALQ8.replace('\"', '\'')
        ALQ9 = 'NULL' if ALQ9 == '\"\"' else ALQ9.replace('\"', '\'')
        ALQ10 = 'NULL' if ALQ10 == '\"\"' else ALQ10.replace('\"', '\'')

        insert_string = (
        "insert into [AMI].[ToHost] ([Market Type], [Completed Work Type], [Work End Date Time], [Business Unit], [Account Number], [Provided Premise Number], [Work Order Number], [Provided Meter Number], [Provided Pass Through], [FSR],"
        "[Found Meter Manufacturer], [Found Meter Number], [Found Meter Reading], [Found Meter Number Of Dials], [Found Meter Size Code], [Found Meter Location Code], [New Meter Manufacturer], [New Meter Number], [New Meter Reading]"
        ",[New Meter Number Of Dials], [New Meter Size Code], [Meter Number Mismatch Indicator], [High/Low Meter Reading Indicator], [Meter Dials Mismatch Indicator], [New Endpoint Type], [New Endpoint ID], [Found Latitude], [Found Longitude]"
      ",[Found GPS Position Dilution of Precision], [Found GPS Horizontal Dilution of Precision], [Found GPS Vertical Dilution of Precision], [Found Altitude], [Found Other AMR Device ID], [Other AMR Device ID Mismatch], [Installer Comment Code]"
      ",[Return To Utility Reason Code], [Comments], [Provided Register ID], [Found Register ID], [Found Water Meter Pipe Size], [Provided Water Meter Register Type], [Found Meter Has Remove Device], [Found Meter Remote Register Reading]"
      ",[Meter Reading Remote Reading Delta], [New Register ID], [New Leak Sensor ID], [New 200W Endpoint Port ID], [New Water Meter Pipe Size], [Register ID Mismatch Indicator], [Found Gas Meter Drive Rate], [Gas Meter Drive Mismatch Indicator]"
      ",[Found Gas Meter is 2 Psig], [Found Gas Meter is Pressure Compensated], [Found Meter Pressure Compensation], [Found Corrector ID], [Corrector ID Mismatch Indicator], [Found Meter Has Remote Device], [Found Meter Remote Index Reading]"
      ",[Meter Index Reading and Remote Index Reading Delta], [Found Meter Corrosion Check], [Read Type Code 1], [Read Type Code 2], [Found Meter Reading 2], [Read Type Code 3], [Found Meter Reading 3], [Read Type Code 4], [Found Meter Reading 4]"
      ",[Read Type Code 5], [Found Meter Reading 5], [Read Type Code 6], [Found Meter Reading 6], [Read Type Code 7], [Found Meter Reading 7], [Read Type Code 8], [Found Meter Reading 8], [Read Type Code 9], [Found Meter Reading 9], [Found Electric Meter Constant]"
      ",[Found Endpoint ID], [Endpoint Id Mismatch Indicator], [Found Endpoint Reading], [Found Endpoint Reading 2], [Found Endpoint Reading 3], [Meter Reading Endpoint Reading Delta], [Found Endpoint Read Status], [Found Endpoint Parameter Problem]"
      ",[Found Leak Sensor ID], [Leak Sensor Id Mismatch], [As Found Question 1], [As Found Question 2], [As Found Question 3], [As Found Question 4], [As Found Question 5], [As Found Question 6], [As Found Question 7], [As Found Question 8]"
      ",[As Found Question 9], [As Found Question 10], [As Left Question 1], [As Left Question 2], [As Left Question 3], [As Left Question 4], [As Left Question 5], [As Left Question 6], [As Left Question 7], [As Left Question 8], [As Left Question 9]"
      ",[As Left Question 10])"
        "values ({},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},"
        "{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{},{})"
        ).format(MarketType, CompletedWorkType, WorkEndDateTime, BusinessUnit, AccountNumber, PremiseNumber, WorkOrderNumber, ProvidedMeterNumber, ProvidedPassThrough, FSR, FoundMeterManufacturer, FoundMeterNumber,
                FoundMeterReading, FoundMeterDials, FoundMeterSizeCode, FoundMeterLocationCode, NewMeterManufacturer, NewMeterNumber, NewMeterReading, NewMeterDials, NewMeterSizeCode, MeterNumMismatch, HLMeterReadingIndicator,
                MeterDialMismatchIndicator, NewEndPointType, NewEndPointID, FoundLatitude, FoundLongitude, FoundGPSDOP, FoundGPSHDOP, FoundGPSVDOP, FoundAltitude, FoundOtherAMRID, OtherAMRMismatchID, InstallerCommentCode, 
                ReturntoUTILReason, Comment, ProvidedRegisterID, FoundRegisterID, FoundWaterMeterPipeSize, ProvidedWMeterRegisterType, FoundMeterHasRemoteDevice, FoundMeterRemoteRegisterReading, MeterReadingRemoteReadingDelta,
                NewRegisterId, NewLeakSensorId, New200WEndpointPortID, NewWaterMeterPipeSize, RegisterIDMismatchIndicator, FoundGasMeterDriveRate, GasMeterDriveMismatchIndicator, FoundGasMeterIs2PSIg, FoundGasMeterIsPressureCompensated, 
                FoundMeterPressureCompensation, FoundCorrectionID, CorrectorIDMismatchIndicator, FoundMeterHasRemoteDevice, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta, FoundMeterCorrosionCheck, ReadTypeCode1, 
                ReadTypeCode2, FoundMeterReading2, ReadTypeCode3, FoundMeterReading3, ReadTypeCode4, FoundMeterReading4, ReadTypeCode5, FoundMeterReading5, ReadTypeCode6, FoundMeterReading6, ReadTypeCode7, FoundMeterReading7, ReadTypeCode8,
                FoundMeterReading8, ReadTypeCode9, FoundMeterReading9, FoundElectricMeterConstant, FoundEndpointID, EndpointIDMismatchIndicator, FoundEndpointReading, FoundEndpointReading2, FoundEndpointReading3, MeterReadingEndpointReadingDelta, 
                FoundEndpointReadStatus, FoundEndpointParameterProblem, FoundLeakSensorID, LeadSensorIDMismatch, AFQ1, AFQ2, AFQ3, AFQ4, AFQ5, AFQ6, AFQ7, AFQ8, AFQ9, AFQ10, ALQ1, ALQ2, ALQ3, ALQ4, ALQ5, ALQ6, ALQ7, ALQ8, ALQ9, ALQ10)

        print (MarketType, CompletedWorkType, WorkEndDateTime, BusinessUnit, AccountNumber, PremiseNumber, WorkOrderNumber, ProvidedMeterNumber, ProvidedPassThrough, FSR, FoundMeterManufacturer, FoundMeterNumber,
                FoundMeterReading, FoundMeterDials, FoundMeterSizeCode, FoundMeterLocationCode, NewMeterManufacturer, NewMeterNumber, NewMeterReading, NewMeterDials, NewMeterSizeCode, MeterNumMismatch, HLMeterReadingIndicator,
                MeterDialMismatchIndicator, NewEndPointType, NewEndPointID, FoundLatitude, FoundLongitude, FoundGPSDOP, FoundGPSHDOP, FoundGPSVDOP, FoundAltitude, FoundOtherAMRID, OtherAMRMismatchID, InstallerCommentCode, 
                ReturntoUTILReason, Comment, ProvidedRegisterID, FoundRegisterID, FoundWaterMeterPipeSize, ProvidedWMeterRegisterType, FoundMeterHasRemoteDevice, FoundMeterRemoteRegisterReading, MeterReadingRemoteReadingDelta,
                NewRegisterId, NewLeakSensorId, New200WEndpointPortID, NewWaterMeterPipeSize, RegisterIDMismatchIndicator, FoundGasMeterDriveRate, GasMeterDriveMismatchIndicator, FoundGasMeterIs2PSIg, FoundGasMeterIsPressureCompensated, 
                FoundMeterPressureCompensation, FoundCorrectionID, CorrectorIDMismatchIndicator, FoundMeterHasRemoteDevice, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta, FoundMeterCorrosionCheck, ReadTypeCode1, 
                ReadTypeCode2, FoundMeterReading2, ReadTypeCode3, FoundMeterReading3, ReadTypeCode4, FoundMeterReading4, ReadTypeCode5, FoundMeterReading5, ReadTypeCode6, FoundMeterReading6, ReadTypeCode7, FoundMeterReading7, ReadTypeCode8,
                FoundMeterReading8, ReadTypeCode9, FoundMeterReading9, FoundElectricMeterConstant, FoundEndpointID, EndpointIDMismatchIndicator, FoundEndpointReading, FoundEndpointReading2, FoundEndpointReading3, MeterReadingEndpointReadingDelta, 
                FoundEndpointReadStatus, FoundEndpointParameterProblem, FoundLeakSensorID, LeadSensorIDMismatch, AFQ1, AFQ2, AFQ3, AFQ4, AFQ5, AFQ6, AFQ7, AFQ8, AFQ9, AFQ10, ALQ1, ALQ2, ALQ3, ALQ4, ALQ5, ALQ6, ALQ7, ALQ8, ALQ9, ALQ10)

        insert_conn = pyodbc.connect(conn_params_WRITE)
        insert_cursor = insert_conn.cursor()
        insert_cursor.execute(insert_string)
        insert_conn.commit()
        insert_cursor.close()
        insert_conn.close()

        print ('')


def getSvcXY(WorkOrderNumber):

    global coord_y
    global coord_x

    target_search = data_source.replace ('XXX', WorkOrderNumber)
   
    meters_response = requests.get (target_search)
    print (meters_response)
    meter_data = meters_response.json()
    print (meter_data)

    for item in meter_data['features']:
        facil_id = item['attributes']['FACILITYID']
        
        # Geometry Info
        coord_y = item['geometry']['y']
        print ('Coord Y: {}'.format(coord_y))
        coord_x = item['geometry']['x']
        print ('Coord X: {}'.format(coord_x))        

    return (coord_y, coord_x)


def ArchiveFromHost():

    date_arch = str(datetime.now().date())
    date_arch = date_arch.replace ('-','')

    archive_string = (
    "select * into [AMI_Archive].[FromHost_{}] from [COBSSDB16TS18B].[WebGIS].[UTIL].[MV_FromHostFile]".format(date_arch)
    )

    arch_conn = pyodbc.connect(conn_params_WRITE)
    arch_cursor = arch_conn.cursor()
    arch_cursor.execute(archive_string)
    arch_conn.commit()
    arch_cursor.close()
    arch_conn.close()

    return

def TruncateToHost():

    clean_string = (
    "truncate table [AMI].[ToHost]"
    )

    clean_conn = pyodbc.connect(conn_params_WRITE)
    clean_cursor = clean_conn.cursor()
    clean_cursor.execute(clean_string)
    clean_conn.commit()
    clean_cursor.close()
    clean_conn.close()

    return

def str_time_prop(start, end, format, prop):

    stime = time.mktime(time.strptime(start, format))
    etime = time.mktime(time.strptime(end, format))

    ptime = stime + prop * (etime - stime)

    return time.strftime(format, time.localtime(ptime))

#-------------------------------------------------------------------------------
#
#
#                                 MAIN SCRIPT
#
#
#-------------------------------------------------------------------------------

# Configure CSV Naming Convention
ToHostCsv = inCsv + '\\' + fileprefix + 'ToHostRAW_' + str(datetime.now().date()) + '.csv'
ASNCsv = inCsv + '\\' + fileprefix + 'ASN_' + str(datetime.now().date()) + '.csv'

ArchiveFromHost()
TruncateToHost()
createData()

