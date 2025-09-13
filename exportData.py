#-------------------------------------------------------------------------------
# Name:        Data Exporter
# Purpose:  This script generates sample data sets for the AMI project.
#
# Author:      John Spence, Spatial Data Administrator, City of Bellevue
#
# Created:  
# Modified:  
# Modification Purpose:  !!!! SFTP has been disabled !!!!
#
#
#-------------------------------------------------------------------------------

# 888888888888888888888888888888888888888888888888888888888888888888888888888888
# ------------------------------- Configuration --------------------------------
# Pretty simple setup.  Just change your settings/configuration below.  Do not
# go below the "DO NOT UPDATE...." line.
#
# 888888888888888888888888888888888888888888888888888888888888888888888888888888

# PyODBC confifguration
conn_params = ('Driver={ODBC Driver 17 for SQL Server};'  # This will require adjustment if you are using a different database.
                      r'Server='
                      'Database=AMITestData;'
                      'Trusted_Connection=yes;'  #Only if you are using a AD account.
#                      r'UID=YourUserName;'  # Comment out if you are using AD authentication.
#                      r'PWD=YourPassword'     # Comment out if you are using AD authentication.
                      )


# Where the Output will reside from the search
inCsv = r"C:\Users\Desktop\Excel"

# File Name Pre-Fix for the Output
fileprefix = 'AMI_'

# SFTP Configurations
sftpServer = ''
sftpLogonUser = ''
sftpLogonPassword = ''  #Poorly encrypted.
sftpPort = 22

# Send confirmation of rebuild to
email_target = ''

# Configure the e-mail server and other info here.
mail_server = ''
mail_from = 'AMI ToHost<noreply@>'

# ------------------------------------------------------------------------------
# DO NOT UPDATE BELOW THIS LINE OR RISK DOOM AND DISPAIR!  Have a nice day!
# ------------------------------------------------------------------------------

# Import Python libraries
import time
import datetime
import pyodbc
import re
import requests, json, collections, string, random, base64
import os, sys, csv, pysftp
import smtplib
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
    
    archiveToHost()
    pullRecords()
    # uploadtoSFTP()
    truncateWorkSpace()
    sentMailNote()
    prepNewWorkSpace()
    cleanTestBank()
    sentMailNoteFinished()

def archiveToHost():

    date_arch = str(datetime.now().date())
    date_arch = date_arch.replace ('-','')

    archive_string = (
    '''select * into [AMI_Archive].[ToHost_{}] from [AMI].[ToHost]'''.format(date_arch))

    arch_conn = pyodbc.connect(conn_params)
    arch_cursor = arch_conn.cursor()
    arch_cursor.execute(archive_string)
    arch_conn.commit()
    arch_cursor.close()
    arch_conn.close()

    return

def uploadtoSFTP():

    # Connect to the ftp server
    cnopts = pysftp.CnOpts()
    cnopts.hostkeys = None
    sftpPassword = base64.b64decode('{}'.format(sftpLogonPassword))

    sftp = pysftp.Connection(sftpServer, username=sftpLogonUser, password=sftpPassword, cnopts=cnopts)

    uploadThis = '{}'.format(ToHostCsv)
    print (uploadThis)

    sftp.chdir('/sftp/exports/FDM_ToHost/Test')
    sftp.put(r'{}'.format(uploadThis))

    for attr in sftp.listdir_attr():
        print (attr.filename, attr)

    sftp.close()

    return

def truncateWorkSpace():

    truncate_string = (
    '''truncate table [AMI].[ToHost]''')

    trun_conn = pyodbc.connect(conn_params)
    trun_cursor = trun_conn.cursor()
    trun_cursor.execute(truncate_string)
    trun_conn.commit()
    trun_cursor.close()
    trun_conn.close()

    return

def sentMailNote():

    mail_priority = '5'
    mail_subject = 'Test ToHost Delivered to SFTP'
    mail_msg = ('A test ToHost has been deliverd to the Itron SFTP site.\n\n[SYSTEM AUTO GENERATED MESSAGE]')

    # Set SMTP Server and configuration of message.
    server = smtplib.SMTP(mail_server)

    send_mail = 'To: {0}\nFrom: {1}\nX-Priority: {2}\nSubject: {3}\n\n{4}'.format(email_target, mail_from, mail_priority, mail_subject, mail_msg)

    server.sendmail(mail_from, email_target, send_mail)

    server.quit()

    return

def prepNewWorkSpace():

    prep_string = (
    '''insert into [AMI].[ToHost] select top 100 * from [AMI_Archive].[ToHost_TestBank] order by newid()''')

    trun_conn = pyodbc.connect(conn_params)
    trun_cursor = trun_conn.cursor()
    trun_cursor.execute(prep_string)
    trun_conn.commit()
    trun_cursor.close()
    trun_conn.close()

    return

def cleanTestBank():

    query_string = (
    '''select [Work Order Number] from [AMI].[ToHost]''')

    query_conn = pyodbc.connect(conn_params)
    query_cursor = query_conn.cursor()
    query_cursor.execute(query_string)
    data = query_cursor.fetchall()
    query_cursor.close()
    query_conn.close()

    for row in data:
        target = row[0]

        prep_string = (
        '''delete from [AMI_Archive].[ToHost_TestBank] where [Work Order Number] = {}'''.format(target))

        trun_conn = pyodbc.connect(conn_params)
        trun_cursor = trun_conn.cursor()
        trun_cursor.execute(prep_string)
        trun_conn.commit()
        trun_cursor.close()
        trun_conn.close()

    return

def sentMailNoteFinished():

    mail_priority = '5'
    mail_subject = 'New ToHost Is Available'
    mail_msg = ('New ToHost data from the test bank has been made available for tomorrows run.\n\n[SYSTEM AUTO GENERATED MESSAGE]')

    # Set SMTP Server and configuration of message.
    server = smtplib.SMTP(mail_server)

    send_mail = 'To: {0}\nFrom: {1}\nX-Priority: {2}\nSubject: {3}\n\n{4}'.format(email_target, mail_from, mail_priority, mail_subject, mail_msg)

    server.sendmail(mail_from, email_target, send_mail)

    server.quit()

    return

def pullRecords():

    query_string = '''select * from [AMI].[ToHost] order by newid()'''


    query_conn = pyodbc.connect(conn_params)
    query_cursor = query_conn.cursor()
    query_cursor.execute(query_string)
    data = query_cursor.fetchall()
    query_cursor.close()
    query_conn.close()

    count = 0
    for row in data:
        MarketType = row[0]
        CompletedWorkType = row[1]
        WorkEndDateTime = row[2]
        BusinessUnit = row[3]
        AccountNumber = row[4]
        PremiseNumber = row[5]
        WorkOrderNumber = row[6]
        ProvidedMeterNumber = row[7]
        ProvidedPassThrough = row[8]
        FSR = row[9]
        FoundMeterManufacturer = row[10]
        FoundMeterNumber = row[11]
        FoundMeterReading = row[12]
        FoundMeterDials = row[13]
        FoundMeterSizeCode = row[14]
        FoundMeterLocationCode = row[15]
        NewMeterManufacturer = row[16]
        NewMeterNumber = row[17]
        NewMeterReading = row[18]
        NewMeterDials = row[19]
        NewMeterSizeCode = row[20]
        MeterNumMismatch = row[21]
        HLMeterReadingIndicator = row[22]
        MeterDialMismatchIndicator = row[23]
        NewEndPointType = row[24]
        NewEndPointID = row[25]
        FoundLatitude = row[26]
        FoundLongitude = row[27]
        FoundGPSDOP = row[28]
        FoundGPSHDOP = row[29]
        FoundGPSVDOP = row[30]
        FoundAltitude = row[31]
        FoundOtherAMRID = row[32]
        OtherAMRMismatchID = row[33]
        InstallerCommentCode = row[34]
        ReturntoUTILReason = row[35]
        Comment = row[36]
        ProvidedRegisterID = row[37]
        FoundRegisterID = row[38]
        FoundWaterMeterPipeSize = row[39]
        ProvidedWMeterRegisterType = row[40]
        FoundMeterHasRemoteDevice = row[41]
        FoundMeterRemoteRegisterReading = row[42]
        MeterReadingRemoteReadingDelta = row[43]
        NewRegisterId = row[44]
        NewLeakSensorId = row[45]
        New200WEndpointPortID = row[46]
        NewWaterMeterPipeSize = row[47]
        RegisterIDMismatchIndicator = row[48]
        FoundGasMeterDriveRate = row[49]
        GasMeterDriveMismatchIndicator = row[50]
        FoundGasMeterIs2PSIg = row[51]
        FoundGasMeterIsPressureCompensated = row[52]
        FoundMeterPressureCompensation = row[53]
        FoundCorrectionID = row[54]
        CorrectorIDMismatchIndicator = row[55]
        FoundMeterHasRemoteDeviceG = row[56]
        FoundMeterRemoteIndexReading = row[57]
        MeterIndexReadingRemoteIndexReadingDelta = row[58]
        FoundMeterCorrosionCheck = row[59]
        ReadTypeCode1 = row[60]
        ReadTypeCode2 = row[61]
        FoundMeterReading2 = row[62]
        ReadTypeCode3 = row[63]
        FoundMeterReading3 = row[64]
        ReadTypeCode4 = row[65]
        FoundMeterReading4 = row[66]
        ReadTypeCode5 = row[67]
        FoundMeterReading5 = row[68]
        ReadTypeCode6 = row[69]
        FoundMeterReading6 = row[70]
        ReadTypeCode7 = row[71]
        FoundMeterReading7 = row[72]
        ReadTypeCode8 = row[73]
        FoundMeterReading8 = row[74]
        ReadTypeCode9 = row[75]
        FoundMeterReading9 = row[76]
        FoundElectricMeterConstant = row[77]
        FoundEndpointID = row[78]
        EndpointIDMismatchIndicator = row[79]
        FoundEndpointReading = row[80]
        FoundEndpointReading2 = row[81]
        FoundEndpointReading3 = row[82]
        MeterReadingEndpointReadingDelta = row[83]
        FoundEndpointReadStatus = row[84]
        FoundEndpointParameterProblem = row[85]
        FoundLeakSensorID = row[86]
        LeadSensorIDMismatch = row[87]
        AFQ1 = row[88]
        AFQ2 = row[89]
        AFQ3 = row[90]
        AFQ4 = row[91]
        AFQ5 = row[92]
        AFQ6 = row[93]
        AFQ7 = row[94]
        AFQ8 = row[95]
        AFQ9 = row[96]
        AFQ10 = row[97]
        ALQ1 = row[98]
        ALQ2 = row[99]
        ALQ3 = row[100]
        ALQ4 = row[101]
        ALQ5 = row[102]
        ALQ6 = row[103]
        ALQ7 = row[104]
        ALQ8 = row[105]
        ALQ9 = row[106]
        ALQ10 = row[107]

##'\"{}\"'.format(MarketType)


        if MarketType is None:
            MarketType = '\"\"'
        else:
           MarketType = '\"{}\"'.format(MarketType)

        if CompletedWorkType is None:
            CompletedWorkType = '\"\"'
        else:
           CompletedWorkType = '\"{}\"'.format(CompletedWorkType)

        if WorkEndDateTime is None:
            WorkEndDateTime = '\"\"'
        else:
            WorkEndDateTime = '{}'.format(WorkEndDateTime)
            if len(WorkEndDateTime) < 14:
               WorkEndDateTime = '\"0{}\"'.format(WorkEndDateTime)
            else:
                WorkEndDateTime = '\"{}\"'.format(WorkEndDateTime)

        if BusinessUnit is None:
            BusinessUnit = '\"\"'
        else:
           BusinessUnit = '\"{}\"'.format(BusinessUnit)

        if AccountNumber is None:
            AccountNumber = '\"\"'
        else:
           AccountNumber = '\"{}\"'.format(AccountNumber)

        if PremiseNumber is None:
            PremiseNumber = '\"\"'
        else:
           PremiseNumber = '\"{}\"'.format(PremiseNumber)

        if WorkOrderNumber is None:
            WorkOrderNumber = '\"\"'
        else:
           WorkOrderNumber = '\"{}\"'.format(WorkOrderNumber)

        if ProvidedMeterNumber is None:
            ProvidedMeterNumber = '\"\"'
        else:
           ProvidedMeterNumber = '\"{}\"'.format(ProvidedMeterNumber)

        if ProvidedPassThrough is None:
            ProvidedPassThrough = '\"\"'
        else:
           ProvidedPassThrough = '\"{}\"'.format(ProvidedPassThrough)

        if FSR is None:
            FSR = '\"\"'
        else:
           FSR = '\"{}\"'.format(FSR)

        if FoundMeterManufacturer is None:
            FoundMeterManufacturer = '\"\"'
        else:
           FoundMeterManufacturer = '\"{}\"'.format(FoundMeterManufacturer)

        if FoundMeterNumber is None:
            FoundMeterNumber = '\"\"'
        else:
           FoundMeterNumber = '\"{}\"'.format(FoundMeterNumber)

        if FoundMeterReading is None:
            FoundMeterReading = '\"\"'
        else:
            # Found meter reading added leading 0
           FoundMeterReading = '\"0{}\"'.format(FoundMeterReading)
           #FoundMeterReading = '\"{}\"'.format(FoundMeterReading)

        if FoundMeterDials is None:
            FoundMeterDials = '\"\"'
        else:
           FoundMeterDials = '\"{}\"'.format(FoundMeterDials)

        if FoundMeterSizeCode is None:
            FoundMeterSizeCode = '\"\"'
        else:
           FoundMeterSizeCode = '\"{}\"'.format(FoundMeterSizeCode)

        if FoundMeterLocationCode is None:
            FoundMeterLocationCode = '\"\"'
        else:
           FoundMeterLocationCode = '\"{}\"'.format(FoundMeterLocationCode)

        if NewMeterManufacturer is None:
            NewMeterManufacturer = '\"\"'
        else:
           NewMeterManufacturer = '\"{}\"'.format(NewMeterManufacturer)

        if NewMeterNumber is None:
            NewMeterNumber = '\"\"'
        else:
           NewMeterNumber = '\"{}\"'.format(NewMeterNumber)

        if NewMeterReading is None:
            NewMeterReading = '\"\"'
        else:
           NewMeterReading = '\"{}\"'.format(NewMeterReading)

        if NewMeterDials is None:
            NewMeterDials = '\"\"'
        else:
           NewMeterDials = '\"{}\"'.format(NewMeterDials)

        if NewMeterSizeCode is None:
            NewMeterSizeCode = '\"\"'
        else:
           NewMeterSizeCode = '\"{}\"'.format(NewMeterSizeCode)

        if MeterNumMismatch is None:
            MeterNumMismatch = '\"\"'
        else:
           MeterNumMismatch = '\"{}\"'.format(MeterNumMismatch)

        if HLMeterReadingIndicator is None:
            HLMeterReadingIndicator = '\"\"'
        else:
           HLMeterReadingIndicator = '\"{}\"'.format(HLMeterReadingIndicator)

        if MeterDialMismatchIndicator is None:
            MeterDialMismatchIndicator = '\"\"'
        else:
           MeterDialMismatchIndicator = '\"{}\"'.format(MeterDialMismatchIndicator)

        if NewEndPointType is None:
            NewEndPointType = '\"\"'
        else:
           NewEndPointType = '\"{}\"'.format(NewEndPointType)

        if NewEndPointID is None:
            NewEndPointID = '\"\"'
        else:
           NewEndPointID = '\"{}\"'.format(NewEndPointID)

        if FoundLatitude is None:
            FoundLatitude = '\"\"'
        else:
           FoundLatitude = '\"{}\"'.format(FoundLatitude)

        if FoundLongitude is None:
            FoundLongitude = '\"\"'
        else:
           FoundLongitude = '\"{}\"'.format(FoundLongitude)

        if FoundGPSDOP is None:
            FoundGPSDOP = '\"\"'
        else:
           FoundGPSDOP = '\"{}\"'.format(FoundGPSDOP)

        if FoundGPSHDOP is None:
            FoundGPSHDOP = '\"\"'
        else:
           FoundGPSHDOP = '\"{}\"'.format(FoundGPSHDOP)

        if FoundGPSVDOP is None:
            FoundGPSVDOP = '\"\"'
        else:
           FoundGPSVDOP = '\"{}\"'.format(FoundGPSVDOP)

        if FoundAltitude is None:
            FoundAltitude = '\"\"'
        else:
           FoundAltitude = '\"{}\"'.format(FoundAltitude)

        if FoundOtherAMRID is None:
            FoundOtherAMRID = '\"\"'
        else:
           FoundOtherAMRID = '\"{}\"'.format(FoundOtherAMRID)

        if OtherAMRMismatchID is None:
            OtherAMRMismatchID = '\"\"'
        else:
           OtherAMRMismatchID = '\"{}\"'.format(OtherAMRMismatchID)

        if InstallerCommentCode is None:
            InstallerCommentCode = '\"\"'
        else:
           InstallerCommentCode = '\"{}\"'.format(InstallerCommentCode)

        if ReturntoUTILReason is None:
            ReturntoUTILReason = '\"\"'
        else:
           ReturntoUTILReason = '\"{}\"'.format(ReturntoUTILReason)

        if Comment is None:
            Comment = '\"\"'
        else:
           Comment = '\"{}\"'.format(Comment)

        if ProvidedRegisterID is None:
            ProvidedRegisterID = '\"\"'
        else:
           ProvidedRegisterID = '\"{}\"'.format(ProvidedRegisterID)

        if FoundRegisterID is None:
            FoundRegisterID = '\"\"'
        else:
           FoundRegisterID = '\"{}\"'.format(FoundRegisterID)

        if FoundWaterMeterPipeSize is None:
            FoundWaterMeterPipeSize = '\"\"'
        else:
           FoundWaterMeterPipeSize = '\"{}\"'.format(FoundWaterMeterPipeSize)

        if ProvidedWMeterRegisterType is None:
            ProvidedWMeterRegisterType = '\"\"'
        else:
           ProvidedWMeterRegisterType = '\"{}\"'.format(ProvidedWMeterRegisterType)

        if FoundMeterHasRemoteDevice is None:
            FoundMeterHasRemoteDevice = '\"\"'
        else:
           FoundMeterHasRemoteDevice = '\"{}\"'.format(FoundMeterHasRemoteDevice)

        if FoundMeterRemoteRegisterReading is None:
            FoundMeterRemoteRegisterReading = '\"\"'
        else:
           FoundMeterRemoteRegisterReading = '\"{}\"'.format(FoundMeterRemoteRegisterReading)

        if MeterReadingRemoteReadingDelta is None:
            MeterReadingRemoteReadingDelta = '\"\"'
        else:
           MeterReadingRemoteReadingDelta = '\"{}\"'.format(MeterReadingRemoteReadingDelta)

        if NewRegisterId is None:
            NewRegisterId = '\"\"'
        else:
           NewRegisterId = '\"{}\"'.format(NewRegisterId)

        if NewLeakSensorId is None:
            NewLeakSensorId = '\"\"'
        else:
           NewLeakSensorId = '\"{}\"'.format(NewLeakSensorId)

        if New200WEndpointPortID is None:
            New200WEndpointPortID = '\"\"'
        else:
           New200WEndpointPortID = '\"{}\"'.format(New200WEndpointPortID)

        if NewWaterMeterPipeSize is None:
            NewWaterMeterPipeSize = '\"\"'
        else:
           NewWaterMeterPipeSize = '\"{}\"'.format(NewWaterMeterPipeSize)

        if RegisterIDMismatchIndicator is None:
            RegisterIDMismatchIndicator = '\"\"'
        else:
           RegisterIDMismatchIndicator = '\"{}\"'.format(RegisterIDMismatchIndicator)

        if FoundGasMeterDriveRate is None:
            FoundGasMeterDriveRate = '\"\"'
        else:
           FoundGasMeterDriveRate = '\"{}\"'.format(FoundGasMeterDriveRate)

        if GasMeterDriveMismatchIndicator is None:
            GasMeterDriveMismatchIndicator = '\"\"'
        else:
           GasMeterDriveMismatchIndicator = '\"{}\"'.format(GasMeterDriveMismatchIndicator)

        if FoundGasMeterIs2PSIg is None:
            FoundGasMeterIs2PSIg = '\"\"'
        else:
           FoundGasMeterIs2PSIg = '\"{}\"'.format(FoundGasMeterIs2PSIg)

        if FoundGasMeterIsPressureCompensated is None:
            FoundGasMeterIsPressureCompensated = '\"\"'
        else:
           FoundGasMeterIsPressureCompensated = '\"{}\"'.format(FoundGasMeterIsPressureCompensated)

        if FoundMeterPressureCompensation is None:
            FoundMeterPressureCompensation = '\"\"'
        else:
           FoundMeterPressureCompensation = '\"{}\"'.format(FoundMeterPressureCompensation)

        if FoundCorrectionID is None:
            FoundCorrectionID = '\"\"'
        else:
           FoundCorrectionID = '\"{}\"'.format(FoundCorrectionID)

        if CorrectorIDMismatchIndicator is None:
            CorrectorIDMismatchIndicator = '\"\"'
        else:
           CorrectorIDMismatchIndicator = '\"{}\"'.format(CorrectorIDMismatchIndicator)

        if FoundMeterHasRemoteDeviceG is None:
            FoundMeterHasRemoteDeviceG = '\"\"'
        else:
           FoundMeterHasRemoteDeviceG = '\"{}\"'.format(FoundMeterHasRemoteDeviceG)

        if FoundMeterRemoteIndexReading is None:
            FoundMeterRemoteIndexReading = '\"\"'
        else:
           FoundMeterRemoteIndexReading = '\"{}\"'.format(FoundMeterRemoteIndexReading)

        if MeterIndexReadingRemoteIndexReadingDelta is None:
            MeterIndexReadingRemoteIndexReadingDelta = '\"\"'
        else:
           MeterIndexReadingRemoteIndexReadingDelta = '\"{}\"'.format(MeterIndexReadingRemoteIndexReadingDelta)

        if FoundMeterCorrosionCheck is None:
            FoundMeterCorrosionCheck = '\"\"'
        else:
           FoundMeterCorrosionCheck = '\"{}\"'.format(FoundMeterCorrosionCheck)

        if ReadTypeCode1 is None:
            ReadTypeCode1 = '\"\"'
        else:
           ReadTypeCode1 = '\"{}\"'.format(ReadTypeCode1)

        if ReadTypeCode2 is None:
            ReadTypeCode2 = '\"\"'
        else:
           ReadTypeCode2 = '\"{}\"'.format(ReadTypeCode2)

        if FoundMeterReading2 is None:
            FoundMeterReading2 = '\"\"'
        else:
           FoundMeterReading2 = '\"{}\"'.format(FoundMeterReading2)

        if ReadTypeCode3 is None:
            ReadTypeCode3 = '\"\"'
        else:
           ReadTypeCode3 = '\"{}\"'.format(ReadTypeCode3)

        if FoundMeterReading3 is None:
            FoundMeterReading3 = '\"\"'
        else:
           FoundMeterReading3 = '\"{}\"'.format(FoundMeterReading3)

        if ReadTypeCode4 is None:
            ReadTypeCode4 = '\"\"'
        else:
           ReadTypeCode4 = '\"{}\"'.format(ReadTypeCode4)

        if FoundMeterReading4 is None:
            FoundMeterReading4 = '\"\"'
        else:
           FoundMeterReading4 = '\"{}\"'.format(FoundMeterReading4)

        if ReadTypeCode5 is None:
            ReadTypeCode5 = '\"\"'
        else:
           ReadTypeCode5 = '\"{}\"'.format(ReadTypeCode5)

        if FoundMeterReading5 is None:
            FoundMeterReading5 = '\"\"'
        else:
           FoundMeterReading5 = '\"{}\"'.format(FoundMeterReading5)

        if ReadTypeCode6 is None:
            ReadTypeCode6 = '\"\"'
        else:
           ReadTypeCode6 = '\"{}\"'.format(ReadTypeCode6)

        if FoundMeterReading6 is None:
            FoundMeterReading6 = '\"\"'
        else:
           FoundMeterReading6 = '\"{}\"'.format(FoundMeterReading6)

        if ReadTypeCode7 is None:
            ReadTypeCode7 = '\"\"'
        else:
           ReadTypeCode7 = '\"{}\"'.format(ReadTypeCode7)

        if FoundMeterReading7 is None:
            FoundMeterReading7 = '\"\"'
        else:
           FoundMeterReading7 = '\"{}\"'.format(FoundMeterReading7)

        if ReadTypeCode8 is None:
            ReadTypeCode8 = '\"\"'
        else:
           ReadTypeCode8 = '\"{}\"'.format(ReadTypeCode8)

        if FoundMeterReading8 is None:
            FoundMeterReading8 = '\"\"'
        else:
           FoundMeterReading8 = '\"{}\"'.format(FoundMeterReading8)

        if ReadTypeCode9 is None:
            ReadTypeCode9 = '\"\"'
        else:
           ReadTypeCode9 = '\"{}\"'.format(ReadTypeCode9)

        if FoundMeterReading9 is None:
            FoundMeterReading9 = '\"\"'
        else:
           FoundMeterReading9 = '\"{}\"'.format(FoundMeterReading9)

        if FoundElectricMeterConstant is None:
            FoundElectricMeterConstant = '\"\"'
        else:
           FoundElectricMeterConstant = '\"{}\"'.format(FoundElectricMeterConstant)

        if FoundEndpointID is None:
            FoundEndpointID = '\"\"'
        else:
           FoundEndpointID = '\"{}\"'.format(FoundEndpointID)

        if EndpointIDMismatchIndicator is None:
            EndpointIDMismatchIndicator = '\"\"'
        else:
           EndpointIDMismatchIndicator = '\"{}\"'.format(EndpointIDMismatchIndicator)

        if FoundEndpointReading is None:
            FoundEndpointReading = '\"\"'
        else:
           FoundEndpointReading = '\"{}\"'.format(FoundEndpointReading)

        if FoundEndpointReading2 is None:
            FoundEndpointReading2 = '\"\"'
        else:
           FoundEndpointReading2 = '\"{}\"'.format(FoundEndpointReading2)

        if FoundEndpointReading3 is None:
            FoundEndpointReading3 = '\"\"'
        else:
           FoundEndpointReading3 = '\"{}\"'.format(FoundEndpointReading3)

        if MeterReadingEndpointReadingDelta is None:
            MeterReadingEndpointReadingDelta = '\"\"'
        else:
           MeterReadingEndpointReadingDelta = '\"{}\"'.format(MeterReadingEndpointReadingDelta)

        if FoundEndpointReadStatus is None:
            FoundEndpointReadStatus = '\"\"'
        else:
           FoundEndpointReadStatus = '\"{}\"'.format(FoundEndpointReadStatus)

        if FoundEndpointParameterProblem is None:
            FoundEndpointParameterProblem = '\"\"'
        else:
           FoundEndpointParameterProblem = '\"{}\"'.format(FoundEndpointParameterProblem)

        if FoundLeakSensorID is None:
            FoundLeakSensorID = '\"\"'
        else:
           FoundLeakSensorID = '\"{}\"'.format(FoundLeakSensorID)

        if LeadSensorIDMismatch is None:
            LeadSensorIDMismatch = '\"\"'
        else:
           LeadSensorIDMismatch = '\"{}\"'.format(LeadSensorIDMismatch)

        if AFQ1 is None:
            AFQ1 = '\"\"'
        else:
           AFQ1 = '\"{}\"'.format(AFQ1)

        if AFQ2 is None:
            AFQ2 = '\"\"'
        else:
           AFQ2 = '\"{}\"'.format(AFQ2)

        if AFQ3 is None:
            AFQ3 = '\"\"'
        else:
           AFQ3 = '\"{}\"'.format(AFQ3)

        if AFQ4 is None:
            AFQ4 = '\"\"'
        else:
           AFQ4 = '\"{}\"'.format(AFQ4)

        if AFQ5 is None:
            AFQ5 = '\"\"'
        else:
           AFQ5 = '\"{}\"'.format(AFQ5)

        if AFQ6 is None:
            AFQ6 = '\"\"'
        else:
           AFQ6 = '\"{}\"'.format(AFQ6)

        if AFQ7 is None:
            AFQ7 = '\"\"'
        else:
           AFQ7 = '\"{}\"'.format(AFQ7)

        if AFQ8 is None:
            AFQ8 = '\"\"'
        else:
           AFQ8 = '\"{}\"'.format(AFQ8)

        if AFQ9 is None:
            AFQ9 = '\"\"'
        else:
           AFQ9 = '\"{}\"'.format(AFQ9)

        if AFQ10 is None:
            AFQ10 = '\"\"'
        else:
           AFQ10 = '\"{}\"'.format(AFQ10)

        if ALQ1 is None:
            ALQ1 = '\"\"'
        else:
           ALQ1 = '\"{}\"'.format(ALQ1)

        if ALQ2 is None:
            ALQ2 = '\"\"'
        else:
           ALQ2 = '\"{}\"'.format(ALQ2)

        if ALQ3 is None:
            ALQ3 = '\"\"'
        else:
           ALQ3 = '\"{}\"'.format(ALQ3)

        if ALQ4 is None:
            ALQ4 = '\"\"'
        else:
           ALQ4 = '\"{}\"'.format(ALQ4)

        if ALQ5 is None:
            ALQ5 = '\"\"'
        else:
           ALQ5 = '\"{}\"'.format(ALQ5)

        if ALQ6 is None:
            ALQ6 = '\"\"'
        else:
           ALQ6 = '\"{}\"'.format(ALQ6)

        if ALQ7 is None:
            ALQ7 = '\"\"'
        else:
           ALQ7 = '\"{}\"'.format(ALQ7)

        if ALQ8 is None:
            ALQ8 = '\"\"'
        else:
           ALQ8 = '\"{}\"'.format(ALQ8)

        if ALQ9 is None:
            ALQ9 = '\"\"'
        else:
           ALQ9 = '\"{}\"'.format(ALQ9)

        if ALQ10 is None:
            ALQ10 = '\"\"'
        else:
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
                               CorrectorIDMismatchIndicator, FoundMeterHasRemoteDeviceG, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta,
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
                               CorrectorIDMismatchIndicator, FoundMeterHasRemoteDeviceG, FoundMeterRemoteIndexReading, MeterIndexReadingRemoteIndexReadingDelta,
                               FoundMeterCorrosionCheck, ReadTypeCode1, ReadTypeCode2, FoundMeterReading2, ReadTypeCode3, FoundMeterReading3, ReadTypeCode4, 
                               FoundMeterReading4, ReadTypeCode5, FoundMeterReading5, ReadTypeCode6, FoundMeterReading6, ReadTypeCode7, FoundMeterReading7, ReadTypeCode8,
                               FoundMeterReading8, ReadTypeCode9, FoundMeterReading9, FoundElectricMeterConstant, FoundEndpointID, EndpointIDMismatchIndicator, FoundEndpointReading,
                               FoundEndpointReading2, FoundEndpointReading3, MeterReadingEndpointReadingDelta, FoundEndpointReadStatus, FoundEndpointParameterProblem, FoundLeakSensorID,
                               LeadSensorIDMismatch, AFQ1, AFQ2, AFQ3, AFQ4, AFQ5, AFQ6, AFQ7, AFQ8, AFQ9, AFQ10, ALQ1, ALQ2, ALQ3, ALQ4, ALQ5, ALQ6, ALQ7, ALQ8, ALQ9, ALQ10))
            except Exception as e:
                print "error writing to csv"
                print e

        csvFile.close()

    return



#-------------------------------------------------------------------------------
#
#
#                                 MAIN SCRIPT
#
#
#-------------------------------------------------------------------------------

# Configure CSV Naming Convention
ToHostCsv = inCsv + '\\' + fileprefix + 'ToHost_' + str(datetime.now().date()) + '.csv'

createData()
