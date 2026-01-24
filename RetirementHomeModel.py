#This program takes basic inputs and creates an operating model for a retirement home
#Create function for suggested values of certain variables (PRDS)
#Add RRSP cost for managers only
#Remove vacation from some managers
#Add model inputs/variables to output
#Add valuation at cap rates
#Add more detailed calculation to monthly salaries and wages

#Spread staffing increases throughout each yearly calc
#Add potential for commercial revenue
#Add excel sheets for breakdown of costs into GL based on percentage of department costs

#Variables to add apartments, DAL etc

#Lease up year other expenses should be a combination of PRD and number of suites, something to account for fixed costs, HVAC, contracts, etc


#DONE!
#More elegant way of determining number of stat holiday days in month
#Years AFTER stable
#toggle for minimum management fee amount
#Input tab check against Yearly tab

import pickle
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
import tkinter as tk

wb = load_workbook(filename = 'QuickModel.xlsx')
consol = wb.active
col = 4


#These are the per resident day starting values which can be modified in the program

PRD = {'Addcare': 2.97, 'Otherincome': 3.53, 'Nursing': 0.18, 'Foodcost': 8.75, 'Foodother': 1.50, 'Housekeeping': 0.60,
       'Lifestyles': 0.61, 'Maintenance': 4.32, 'Admin': 6.00, 'Marketing': 2.66, 'Utility': 7.56, 'Proptax': 3.65}      




PRDGreenHill = {'Addcare': 8.88, 'Otherincome': 3.26, 'Nursing': 0.46, 'Foodcost': 9.12, 'Foodother': 1.44, 'Housekeeping': 0.51,
       'Lifestyles': 0.82, 'Maintenance': 3.86, 'Admin': 7.57, 'Marketing': 4.17, 'Utility': 5.58, 'Proptax': 6.74}      


PRDRosePark = {'Addcare': 3.68, 'Otherincome': 2.97, 'Nursing': 0.15, 'Foodcost': 8.14, 'Foodother': 1.40, 'Housekeeping': 0.55,
       'Lifestyles': 0.62, 'Maintenance': 4.35, 'Admin': 5.79, 'Marketing': 2.73, 'Utility': 6.9, 'Proptax': 4.44}      


PRDBayRidge = {'Addcare': 5.62, 'Otherincome': 3.39, 'Nursing': 0.51, 'Foodcost': 9.06, 'Foodother': 1.83, 'Housekeeping': 0.43,
       'Lifestyles': 0.82, 'Maintenance': 5.81, 'Admin': 6.91, 'Marketing': 6.01, 'Utility': 8.44, 'Proptax': 3.94}      


PRDJVL= {'Addcare': 10.72, 'Otherincome': 2.04, 'Nursing': 0.53, 'Foodcost': 7.43, 'Foodother': 0.90, 'Housekeeping': 0.90,
       'Lifestyles': 0.88, 'Maintenance': 4.80, 'Admin': 5.42, 'Marketing': 1.51, 'Utility': 5.90, 'Proptax': 1.80}      


PRDJVS = {'Addcare': 0.97, 'Otherincome': 1.76, 'Nursing': 0.00, 'Foodcost': 8.33, 'Foodother': 1.91, 'Housekeeping': 0.33,
       'Lifestyles': 0.77, 'Maintenance': 6.11, 'Admin': 6.15, 'Marketing': 1.93, 'Utility': 9.19, 'Proptax': 3.11}      


PRDOVR = {'Addcare': 13.76, 'Otherincome': 1.24, 'Nursing': 0.37, 'Foodcost': 8.64, 'Foodother': 0.91, 'Housekeeping': 0.87,
       'Lifestyles': 0.78, 'Maintenance': 1.90, 'Admin': 7.51, 'Marketing': 1.97, 'Utility': 5.83, 'Proptax': 4.48}      


PRDPineValley = {'Addcare': 5.84, 'Otherincome': 2.83, 'Nursing': 0.37, 'Foodcost': 9.17, 'Foodother': 1.49, 'Housekeeping': 0.36,
       'Lifestyles': 1.21, 'Maintenance': 3.73, 'Admin': 6.12, 'Marketing': 4.70, 'Utility': 9.00, 'Proptax': 6.50}      


PRDGraniteRidge = {'Addcare': 0.00, 'Otherincome': 1.37, 'Nursing': 0.54, 'Foodcost': 9.67, 'Foodother': 1.46, 'Housekeeping': 0.59,
       'Lifestyles': 0.99, 'Maintenance': 5.31, 'Admin': 3.91, 'Marketing': 2.13, 'Utility': 5.28, 'Proptax': 9.18}      


PRDRegalMeadow = {'Addcare': 3.32, 'Otherincome': 1.19, 'Nursing': 0.22, 'Foodcost': 8.33, 'Foodother': 2.27, 'Housekeeping': 0.55,
       'Lifestyles': 0.89, 'Maintenance': 3.05, 'Admin': 3.76, 'Marketing': 2.46, 'Utility': 4.79, 'Proptax': 4.61}      


PRDHillview = {'Addcare': 10.65, 'Otherincome': 2.45, 'Nursing': 1.05, 'Foodcost': 10.69, 'Foodother': 1.71, 'Housekeeping': 0.77,
       'Lifestyles': 2.67, 'Maintenance': 10.44, 'Admin': 7.80, 'Marketing': 2.09, 'Utility': 11.46, 'Proptax': 4.26}      


PRDWalterPark = {'Addcare': 3.33, 'Otherincome': 3.70, 'Nursing': 0.34, 'Foodcost': 8.85, 'Foodother': 1.38, 'Housekeeping': 0.80,
       'Lifestyles': 0.68, 'Maintenance': 4.03, 'Admin': 6.67, 'Marketing': 1.40, 'Utility': 6.75, 'Proptax': 3.69}      


#These are basic inputs, information about the retirement home that will be used in calculations later, these can also be modified in the program
#Suitecount = number of suites in the building
#Permocc = percentage of permanent suites occupied when the building is stable
#Secocc = percentage of occupied permanent suites that have a second occupant
#Rate - monthly average rate of the suite in the building
#Secrate - monthly rate for second occupancy
#Resprate - daily rate for respite stays
#Benefits - benefits cost as a percentage, includes vacation but not RRSP (managers only)
#RRSP - RRSP matching rate as a percentage (Managers only)
#Mgmt - management fee as a percentage of revenue
#Vac - Vacation as a percentage (to be used to reduce vacation cost for managers)
#Facilityname - name of the property
#Year - year the model is based on
#Addcarecost - percentage of additional care revenue that will go to cost
#Respocc - average number of respite suites occupied throughout the year (can be a decimal)
#Rentinc - percentage rents will be increases throughout the year
#Staffinc - percentage staffing rates will be increased throughout the year
#Otherinc - percentage other expenses will be increased throughout the year

Input = {'Suitecount': 121, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.989, 'Secocc': 0.15, 'Rate': 5382.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.2666, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06, 'Facilityname': 'Walter Park', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 0.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03, 'Sick': 0.0308, 'CPP': 0.0470,
         'EI': 0.02282, 'EHT': 0.0195, 'WSIB': 0.014, 'Health': 0.025, 'Dental': 0.01, 'Life': 0.00, 'StaffMeals': 0.0028, 'LTD': 0.0,
         'Uniform': 0.00, 'HSA': 0.00, 'ALRate': 1500, 'Startmonth': 'Jan', 'MinMgmt': 0}


InputGreenHill = {'Suitecount': 120, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4924.00, 'SecRate': 650.00, 'RespRate': 100.00,
         'Benefits': 0.2896, 'RRSP': 0.05, 'Mgmt': 0.0452, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Green Hill', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputRosePark = {'Suitecount': 126, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4975.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.3014, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Rose Park', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputBayRidge = {'Suitecount': 129, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4878.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.2939, 'RRSP': 0.05, 'Mgmt': 0.0452, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Bay Ridge', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputJVL = {'Suitecount': 128, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 3150.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.3176, 'RRSP': 0.05, 'Mgmt': 0.0452, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'James View Living Centre', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputJVS = {'Suitecount': 39, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 3917.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.2799, 'RRSP': 0.05, 'Mgmt': 0.0452, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'James View Suites', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 0.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputJVR = {'Suitecount': 118, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4399.00, 'SecRate': 600.00, 'RespRate': 100.00,
         'Benefits': 0.3018, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'James View on the River', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputPineValley = {'Suitecount': 125, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 6213.00, 'SecRate': 746.00, 'RespRate': 100.00,
         'Benefits': 0.2811, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Pine Valley', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputGraniteRidge = {'Suitecount': 104, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4731.00, 'SecRate': 690.00, 'RespRate': 100.00,
         'Benefits': 0.2790, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Granite Ridge', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 0.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputRegalMeadow = {'Suitecount': 118, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 4518.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.2919, 'RRSP': 0.05, 'Mgmt': 0.04, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Regal Meadow', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputHillview = {'Suitecount': 70, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 6417.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.3166, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Hill View', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 0.50, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}

InputWalterPark = {'Suitecount': 121, 'ALsuites': 20, 'ALdaily': 1.5, 'Permocc': 0.95, 'Secocc': 0.15, 'Rate': 5298.00, 'SecRate': 700.00, 'RespRate': 100.00,
         'Benefits': 0.2866, 'RRSP': 0.05, 'Mgmt': 0.0565, 'Vac': 0.04, 'Stat': 0.06,  'Facilityname': 'Walter Park', 'Year': 2017,
         'Addcarecost': 0.65, 'Respocc': 1.00, 'Rentinc': 0.03, 'Staffinc': 0.03, 'Otherinc': 0.03}




#Lease up Variables

LeaseUp = {
'Years': 3,
'YearsAfter': 10,
'm1': 13,
'm2': 13,
'm3': 13,
'm4': 13,
'm5': 13,
'm6': 13,
'm7': 13,
'm8': 13,
'm9': 13,
'm10': 13,
'm11': 13,
'm12': 13,
'm13': 13,
'm14': 13,
'm15': 13,
'm16': 13,
'm17': 13,
'm18': 13,
'm19': 13,
'm20': 13,
'm21': 13,
'm22': 13,
'm23': 13,
'm24': 13,
'm25': 13,
'm26': 13,
'm27': 13,
'm28': 13,
'm29': 13,
'm30': 13,
'm31': 13,
'm32': 13,
'm33': 13,
'm34': 13,
'm35': 13,
'm36': 13,
'm37': 13,
'm38': 13,
'm39': 13,
'm40': 13,
'm41': 13,
'm42': 13,
'm43': 13,
'm44': 13,
'm45': 13,
'm46': 13,
'm47': 13,
'm48': 13,
'FillType':
'StraightLine'}





#Statement Output Columns

Column = ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O']



#Variables that hold staffing information, (bi weekly hours, rate of pay)

#Eventually do these monthly to apply increases partway through the year

Doc = [80, 31]
RN = [0, 22]
RPN = [336, 22]
PSW = [483, 17]
UCP = [16, 18]

ExecChef = [80, 28]
Sous = [80, 20]
Cook = [232, 17]
Server = [656, 14]
Dietaide = [0, 14]
Prepcook = [0, 17]
Breakcook = [0, 17]
Maitred = [105, 18]
Dishwasher = [105, 14]

Housekeeper = [420, 14]
Laundry = [0, 14]

Maintmanager = [80, 26]
Maintassist = [60, 18]

Lifestylemanager = [80, 24]
Lifestyleassist = [75, 15]
Rectherapist = [0, 22]
Driver = [20, 15]

Marketer = [160, 31]

ED = [80, 47.28]
Officemanager = [80, 21.04]
Concierge = [202, 14.79]

Month = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']


#Getting back the objects:

try:

    with open('objs.pickle', 'rb') as f:  # Python 3: open(..., 'rb')
        PRD, Input, LeaseUp, Doc, RN, RPN, PSW, UCP, ExecChef, Sous, Cook, Server, Dietaide, Prepcook, Breakcook, Maitred, Dishwasher, Housekeeper, Laundry, Maintmanager, Maintassist, Lifestylemanager, Lifestyleassist, Rectherapist, Driver, Marketer, ED, Officemanager, Concierge = pickle.load(f)
    print("Loading Variables")

except:

    print("Unable to open pickle save file")
    pass




#Set months, stat holidays


if Input['Startmonth'] == 'Jan':

    Month = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

    MonthNo = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]

    StatHoliday = [1, 1, 0, 1, 1, 0, 1, 1, 1, 1, 0, 2]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

elif Input['Startmonth'] == 'Feb':

    Month = ['Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan']

    MonthNo = [11, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10]

    StatHoliday = [1, 0, 1, 1, 0, 1, 1, 1, 1, 0, 2, 1]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1]

elif Input['Startmonth'] == 'Mar':

    Month = ['Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb']

    MonthNo = [10, 11, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9]

    StatHoliday = [0, 1, 1, 0, 1, 1, 1, 1, 0, 2, 1, 1]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1]

elif Input['Startmonth'] == 'Apr':

    Month = ['Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar']

    MonthNo = [9, 10, 11, 0, 1, 2, 3, 4, 5, 6, 7, 8]

    StatHoliday = [1, 1, 0, 1, 1, 1, 1, 0, 2, 1, 1, 0]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1]

elif Input['Startmonth'] == 'May':

    Month = ['May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr']

    MonthNo = [8, 9, 10, 11, 0, 1, 2, 3, 4, 5, 6, 7]

    StatHoliday = [1, 0, 1, 1, 1, 1, 0, 2, 1, 1, 0, 1]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Jun':

    Month = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May']

    MonthNo = [7, 8, 9, 10, 11, 0, 1, 2, 3, 4, 5, 6]

    StatHoliday = [0, 1, 1, 1, 1, 0, 2, 1, 1, 0, 1, 1]

    Yearadj = [0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Jul':

    Month = ['Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']

    MonthNo = [6, 7, 8, 9, 10, 11, 0, 1, 2, 3, 4, 5]

    StatHoliday = [1, 1, 1, 1, 0, 2, 1, 1, 0, 1, 1, 0]

    Yearadj = [0, 0, 0, 0, 0, 1, 1, 1, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Aug':

    Month = ['Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul']

    MonthNo = [5, 6, 7, 8, 9, 10, 11, 0, 1, 2, 3, 4]

    StatHoliday = [1, 1, 1, 0, 2, 1, 1, 0, 1, 1, 0, 1]

    Yearadj = [0, 0, 0, 0, 1, 1, 1, 1, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Sep':

    Month = ['Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug']

    MonthNo = [4, 5, 6, 7, 8, 9, 10, 11, 0, 1, 2, 3]

    StatHoliday = [1, 1, 0, 2, 1, 1, 0, 1, 1, 0, 1, 1]

    Yearadj = [0, 0, 0, 1, 1, 1, 1, 1, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Oct':

    Month = ['Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep']

    MonthNo = [3, 4, 5, 6, 7, 8, 9, 10, 11, 0, 1, 2]

    StatHoliday = [1, 0, 2, 1, 1, 0, 1, 1, 0, 1, 1, 1]

    Yearadj = [0, 0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Nov':

    Month = ['Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct']

    MonthNo = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 0, 1]

    StatHoliday = [0, 2, 1, 1, 0, 1, 1, 0, 1, 1, 1, 1]

elif Input['Startmonth'] == 'Dec':

    Month = ['Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov']

    MonthNo = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 0]

    StatHoliday = [2, 1, 1, 0, 1, 1, 0, 1, 1, 1, 1, 0]

    Yearadj = [0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1]

else:

    print("Month Error")    




def stablecalc():

    #Initial Variables

    global col

    AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ResdaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    DaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthSec = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Resdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 


    Permoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Secoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Respoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabResdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthAdd = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthOther = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



    StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabPermoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabSecoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabRespoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Addcare = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Nursingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Food = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Foodother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylesother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintenanceother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Adminother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Utilities = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Proptax = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Managementfee = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Totalother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



    Permrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Secrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Resprevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Carerevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Otherrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Totalrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StatPercent = Input['Stat']

    Docmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

    RNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    RPNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    PSWmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    UCPmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    ExecChefmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Sousmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Cookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Servermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dietaidemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Prepcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Breakcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maitredmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dishwashermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Laundrymonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintmanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestyleassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Rectherapistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Drivermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    EDmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Officemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Conciergemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Nursingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Foodmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintenancemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Adminmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Managementmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ManagerBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    PSWhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Cookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Serverhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dietaidehours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Prepcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Breakcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeeperhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestyleassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



    AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Secrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Carerevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Otherrevnenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ResdaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    DaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    DaysYear = 0

    z = 0


    #Revenue Calculations

    Permoccupied = Input['Suitecount']*Input['Permocc']

    Secoccupied = Permoccupied*Input['Secocc']

    Respoccupied = Input['Respocc']

    #Leapyear variable stores year in which the month of February falls

    Leapyear = Input['Year']

    if Input['Startmonth'] == 'Jan' or 'Feb':

        Leapyear = Leapyear

    else:

        Leapyear = Leapyear + 1


    #Resident Days Calcs

    if Leapyear % 4 == 0:

        DaysYear = 366

        Resdays = (Permoccupied + Secoccupied + Respoccupied) * 366

        ResdaysMonth[MonthNo[0]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[1]] = (Permoccupied + Secoccupied + Respoccupied) * 29

        ResdaysMonth[MonthNo[2]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[3]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[4]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[5]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[6]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[7]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[8]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[9]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[10]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[11]] = (Permoccupied + Secoccupied + Respoccupied) * 31


        DaysMonth[MonthNo[0]] = 31

        DaysMonth[MonthNo[1]] = 29

        DaysMonth[MonthNo[2]] = 31

        DaysMonth[MonthNo[3]] = 30

        DaysMonth[MonthNo[4]] = 31

        DaysMonth[MonthNo[5]] = 30

        DaysMonth[MonthNo[6]] = 31

        DaysMonth[MonthNo[7]] = 31

        DaysMonth[MonthNo[8]] = 30

        DaysMonth[MonthNo[9]] = 31

        DaysMonth[MonthNo[10]] = 30

        DaysMonth[MonthNo[11]] = 31

    else:

        DaysYear = 365

        Resdays = (Permoccupied + Secoccupied + Respoccupied) * 365

        ResdaysMonth[MonthNo[0]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[1]] = (Permoccupied + Secoccupied + Respoccupied) * 28

        ResdaysMonth[MonthNo[2]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[3]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[4]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[5]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[6]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[7]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[8]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[9]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        ResdaysMonth[MonthNo[10]] = (Permoccupied + Secoccupied + Respoccupied) * 30

        ResdaysMonth[MonthNo[11]] = (Permoccupied + Secoccupied + Respoccupied) * 31

        DaysMonth[MonthNo[0]] = 31

        DaysMonth[MonthNo[1]] = 28

        DaysMonth[MonthNo[2]] = 31

        DaysMonth[MonthNo[3]] = 30

        DaysMonth[MonthNo[4]] = 31

        DaysMonth[MonthNo[5]] = 30

        DaysMonth[MonthNo[6]] = 31

        DaysMonth[MonthNo[7]] = 31

        DaysMonth[MonthNo[8]] = 30

        DaysMonth[MonthNo[9]] = 31

        DaysMonth[MonthNo[10]] = 30

        DaysMonth[MonthNo[11]] = 31




    while z < 12:



        if z == 0:

            AvgRate[z] = Input['Rate']

        else:

            AvgRate[z] = AvgRate[z-1]*((1+(((1+Input['Rentinc'])**(1/12))-1)))



        MonthRent[z] = AvgRate[z]*Permoccupied
        Secrevenue[z] = Secoccupied * Input['SecRate']
        Resprevenue[z] = DaysMonth[z] * Input['RespRate'] * Input['Respocc']
        Carerevenue[z] = ResdaysMonth[z] * PRD['Addcare']
        Otherrevenue[z] = ResdaysMonth[z] * PRD['Otherincome']       


        z = z + 1


    Permrevenue = sum(MonthRent)

    TotSecrevenue = sum(Secrevenue)

    TotResprevenue = sum(Resprevenue)

    TotCarerevenue = sum(Carerevenue)

    TotOtherrevenue = sum(Otherrevenue)
 

    Totalrevenue = Permrevenue + TotSecrevenue + TotResprevenue + TotCarerevenue + TotOtherrevenue


    #Other Expense Calculations



    Addcare = Input['Addcarecost'] * TotCarerevenue        

    z = 0

    while z < 12:


        Nursingother[z] = PRD['Nursing'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Food[z] = PRD['Foodcost'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Foodother[z] = PRD['Foodother'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Housekeepingother[z] = PRD['Housekeeping'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Lifestylesother[z] = PRD['Lifestyles'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Maintenanceother[z] = PRD['Maintenance'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Adminother[z] = PRD['Admin'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Marketingother[z] = PRD['Marketing'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Utilities[z] = PRD['Utility'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        Proptax[z] = PRD['Proptax'] * ResdaysMonth[z] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(z))

        z = z + 1


    Managementfee = Input['Mgmt'] * Totalrevenue

    Totalother = sum(Nursingother) + sum(Food) + sum(Foodother) + sum(Housekeepingother) + sum(Lifestylesother) + sum(Maintenanceother) + sum(Adminother) + sum(Marketingother) + sum(Utilities) + sum(Proptax) + Managementfee


    #Staffing Expense Calculations


    MonthBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ManagerBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    #Stat Holiday pay as percentage of gross pay

    StatPercent = Input['Stat']

    s = 0

    while s < 12:

        MonthBenefits[s] = (1+Input['Benefits']+(StatHoliday[s]*StatPercent))
        ManagerBenefits[s] = (1+(Input['Benefits']+Input['RRSP']))


        s = s + 1


    #Monthly Staffing Cost


    Docmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

    RNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    RPNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    PSWmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    UCPmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    ExecChefmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Sousmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Cookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Servermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dietaidemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Prepcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Breakcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maitredmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dishwashermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Laundrymonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintmanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestyleassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Rectherapistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Drivermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    EDmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Officemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Conciergemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Nursingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Foodmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintenancemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Adminmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Managementmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]









    #need to take away vacation pay from managers (stat done)

    for i in range(len(Docmonth)):

        Docmonth[i] = Doc[0] * Doc[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        RNmonth[i] = RN[0] * RN[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))  

        RPNmonth[i] = RPN[0] * RPN[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        PSWmonth[i] = PSW[0] * PSW[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        UCPmonth[i] = UCP[0] * UCP[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 


        ExecChefmonth[i] = ExecChef[0] * ExecChef[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        Sousmonth[i] = Sous[0] * Sous[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        Cookmonth[i] = Cook[0] * Cook[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i)) 

        Servermonth[i] = Server[0] * Server[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Dietaidemonth[i] = Dietaide[0] * Dietaide[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Prepcookmonth[i] = Prepcook[0] * Prepcook[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Breakcookmonth[i] = Breakcook[0] * Breakcook[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Maitredmonth[i] = Maitred[0] * Maitred[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Dishwashermonth[i] = Dishwasher[0] * Dishwasher[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Housekeepermonth[i] = Housekeeper[0] * Housekeeper[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Laundrymonth[i] = Laundry[0] * Laundry[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Maintmanagermonth[i] = Maintmanager[0] * Maintmanager[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Maintassistmonth[i] = Maintassist[0] * Maintassist[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Lifestylemanagermonth[i] = Lifestylemanager[0] * Lifestylemanager[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Lifestyleassistmonth[i] = Lifestyleassist[0] * Lifestyleassist[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Rectherapistmonth[i] = Rectherapist[0] * Rectherapist[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Drivermonth[i] = Driver[0] * Driver[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Marketermonth[i] = Marketer[0] * Marketer[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        EDmonth[i] = ED[0] * ED[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Officemanagermonth[i] = Officemanager[0] * Officemanager[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))

        Conciergemonth[i] = Concierge[0] * Concierge[1] * MonthBenefits[i] * (DaysMonth[i]/14) * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(i))


        Nursingmonth[i] = Docmonth[i] + RNmonth[i] + RPNmonth[i] + PSWmonth[i] + UCPmonth[i]

        Foodmonth[i] = ExecChefmonth[i] + Sousmonth[i] + Cookmonth[i] + Servermonth[i] + Dietaidemonth[i] + Prepcookmonth[i] + Breakcookmonth[i] + Maitredmonth[i] + Dishwashermonth[i] 

        Housekeepingmonth[i] = Housekeepermonth[i] + Laundrymonth[i]

        Maintenancemonth[i] = Maintmanagermonth[i] + Maintassistmonth[i]

        Lifestylemonth[i] = Lifestylemanagermonth[i] + Lifestyleassistmonth[i] + Rectherapistmonth[i] + Drivermonth[i]

        Marketingmonth[i] = Marketermonth[i]

        Adminmonth[i] = EDmonth[i] + Officemanagermonth[i] + Conciergemonth[i]



        if ((MonthRent[i] + (Secrevenue[i]) + (Resprevenue[i]) + (Carerevenue[i]) + (Otherrevenue[i]))*Input['Mgmt']) > Input['MinMgmt']:

            Managementmonth[i] = (MonthRent[i] + (Secrevenue[i]) + (Resprevenue[i]) + (Carerevenue[i]) + (Otherrevenue[i]))*Input['Mgmt']

        else:

            Managementmonth[i] = Input['MinMgmt']



        s = s + 1    




    #Nursing

    Doccost = Doc[0] * Doc[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    RNcost = RN[0] * RN[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2)) 

    RPNcost = RPN[0] * RPN[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    PSWcost = PSW[0] * PSW[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    UCPcost = UCP[0] * UCP[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    NursingSalaries = round(Doccost + RNcost + RPNcost + PSWcost + UCPcost, 0)


    #Food


    ExecChefcost = ExecChef[0] * ExecChef[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Souscost = Sous[0] * Sous[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Cookcost = Cook[0] * Cook[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Servercost = Server[0] * Server[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Dietaidecost = Dietaide[0] * Dietaide[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Prepcookcost = Prepcook[0] * Prepcook[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Breakcookcost = Breakcook[0] * Breakcook[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Maitredcost = Maitred[0] * Maitred[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Dishwashercost = Dishwasher[0] * Dishwasher[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    FoodSalaries = round(ExecChefcost + Souscost + Cookcost + Servercost + Dietaidecost + Prepcookcost + Breakcookcost + Maitredcost + Dishwashercost, 0)


    #Housekeeping


    Housekeepercost = Housekeeper[0] * Housekeeper[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Laundrycost = Laundry[0] * Laundry[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    HousekeepingSalaries = round(Housekeepercost + Laundrycost, 0)


    #Maintenance


    Maintmanagercost = Maintmanager[0] * Maintmanager[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Maintassistcost = Maintassist[0] * Maintassist[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    MaintenanceSalaries = round(Maintmanagercost + Maintassistcost, 0)


    #Lifestyles


    Lifestylemanagercost = Lifestylemanager[0] * Lifestylemanager[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Lifestyleassistcost = Lifestyleassist[0] * Lifestyleassist[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Rectherapistcost = Rectherapist[0] * Rectherapist[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Drivercost = Driver[0] * Driver[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    LifestylesSalaries = round(Lifestylemanagercost + Lifestyleassistcost + Rectherapistcost + Drivercost, 0)


    #Marketing


    Marketercost = Marketer[0] * Marketer[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    MarketingSalaries = round(Marketercost, 0)


    #Admin


    EDcost = ED[0] * ED[1] * (1+(Input['Benefits'] + Input['RRSP'])) * 26 * (1 + (Input['Staffinc'] / 2))

    Officemanagercost = Officemanager[0] * Officemanager[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

    Conciergecost = Concierge[0] * Concierge[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


    AdminSalaries = round(EDcost + Officemanagercost + Conciergecost, 0)


    TotalSalaries = NursingSalaries + FoodSalaries + HousekeepingSalaries + LifestylesSalaries + MaintenanceSalaries + AdminSalaries + MarketingSalaries





    source = wb.active


    stable = wb['yearly']

    stable = wb.copy_worksheet(stable)

    stable.title = "Year " + str(LeaseUp['Years'])+ " Stable"

    print("Writing to excel")



    stable['A1'] = Input['Facilityname']
    stable['A2'] = str(Input['Suitecount'])+" Units"
    stable['A3'] = str(Input['Year']) + " Stabilized Model"
    stable['A4'] = ""
    stable['A5'] = "Revenues"
    stable['A6'] = ""
    stable['A7'] = "Rent Revenue"
    stable['A8'] = "Second Occupant"
    stable['A9'] = "Respite"
    stable['A10'] = "Additional Care"
    stable['A11'] = "Other Revenue"
    stable['A12'] = ""
    stable['A13'] = "Total Revenue"
    stable['A14'] = ""
    stable['A15'] = ""
    stable['A16'] = "Expenses"
    stable['A17'] = ""
    stable['A18'] = "Salaries and Wages"
    stable['A19'] = ""
    stable['A20'] = "Additional Care"
    stable['A21'] = "Nursing"
    stable['A22'] = "Food Service"
    stable['A23'] = "Housekeeping"
    stable['A24'] = "Lifestyles"
    stable['A25'] = "Maintenance"
    stable['A26'] = "Administration"
    stable['A27'] = "Marketing"
    stable['A28'] = ""
    stable['A29'] = "Total Salaries and Wages"
    stable['A30'] = ""
    stable['A31'] = ""
    stable['A32'] = "Other Expenses"
    stable['A33'] = ""
    stable['A34'] = "Nursing"
    stable['A35'] = "Food Cost"
    stable['A36'] = "Food Other"
    stable['A37'] = "Housekeeping"
    stable['A38'] = "Lifestyles"
    stable['A39'] = "Maintenance"
    stable['A40'] = "Administration"
    stable['A41'] = "Marketing" 
    stable['A42'] = "Utilities" 
    stable['A43'] = "Property Taxes"
    stable['A44'] = ""
    stable['A45'] = "Total Other Expenses"
    stable['A46'] = ""
    stable['A47'] = "Management Fees"
    stable['A48'] = ""
    stable['A49'] = "Total Expenses"
    stable['A50'] = ""
    stable['A51'] = ""
    stable['A52'] = "Net Operating Income"


    stable['B7'] = Permrevenue
    stable['B8'] = TotSecrevenue
    stable['B9'] = TotResprevenue
    stable['B10'] = TotCarerevenue
    stable['B11'] = TotOtherrevenue
    stable['B12'] = ""
    stable['B13'] = "=SUM(B7:B11)"
    stable['B14'] = ""
    stable['B15'] = ""
    stable['B16'] = ""
    stable['B17'] = ""
    stable['B18'] = ""
    stable['B19'] = ""
    stable['B20'] = Addcare
    stable['B21'] = sum(Nursingmonth)
    stable['B22'] = sum(Foodmonth)
    stable['B23'] = sum(Housekeepingmonth)
    stable['B24'] = sum(Lifestylemonth)
    stable['B25'] = sum(Maintenancemonth)
    stable['B26'] = sum(Adminmonth)
    stable['B27'] = sum(Marketingmonth)
    stable['B28'] = ""
    stable['B29'] = "=SUM(B20:B27)"
    stable['B30'] = ""
    stable['B31'] = ""
    stable['B32'] = ""
    stable['B33'] = ""
    stable['B34'] = sum(Nursingother)
    stable['B35'] = sum(Food)
    stable['B36'] = sum(Foodother)
    stable['B37'] = sum(Housekeepingother)
    stable['B38'] = sum(Lifestylesother)
    stable['B39'] = sum(Maintenanceother)
    stable['B40'] = sum(Adminother)
    stable['B41'] = sum(Marketingother)
    stable['B42'] = sum(Utilities)
    stable['B43'] = sum(Proptax)
    stable['B44'] = ""
    stable['B45'] = "=SUM(B34:B43)"
    stable['B46'] = ""
    stable['B47'] = sum(Managementmonth)
    stable['B48'] = ""
    stable['B49'] = "=SUM(B29, B45, B47)"
    stable['B50'] = ""
    stable['B51'] = ""
    stable['B52'] = "=B13-B49"




    #Set Starting Column

    x = 0

    while x < 12:

        counter = 3


        stable[Column[x]+str(counter)] = Permoccupied
        counter += 1            
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = Month[x]+" "+str(Input['Year']+Yearadj[x])
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = float(MonthRent[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Secrevenue[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(DaysMonth[x] *Respoccupied*Input['RespRate'])
        counter += 1
        stable[Column[x]+str(counter)] = float(Carerevenue[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Otherrevenue[x])
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = "=SUM("+Column[x]+"7:"+Column[x]+"11)"
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = float(Addcare*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(Nursingmonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Foodmonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Housekeepingmonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Lifestylemonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Maintenancemonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Adminmonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = float(Marketingmonth[x])
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = "=SUM("+Column[x]+"20:"+Column[x]+"27)"
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Nursingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Food)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Foodother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Housekeepingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Lifestylesother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Maintenanceother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Adminother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Marketingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Utilities)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = float(sum(Proptax)*(ResdaysMonth[x]/Resdays))
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = "=SUM("+Column[x]+"34:"+Column[x]+"43)"
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = Managementmonth[x]
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = "=SUM("+Column[x]+"29, "+Column[x]+"45, "+Column[x]+"47)"
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = ""
        counter += 1
        stable[Column[x]+str(counter)] = "="+Column[x]+"13-"+Column[x]+"49"


        counter = 3


        consol[get_column_letter(col)+str(counter)] = Permoccupied
        counter += 1            
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = Month[x]+" "+str(Input['Year']+Yearadj[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(MonthRent[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Secrevenue[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(DaysMonth[x] *Respoccupied*Input['RespRate'])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Carerevenue[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Otherrevenue[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"7:"+get_column_letter(col)+"11)"
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Addcare*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Nursingmonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Foodmonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Housekeepingmonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Lifestylemonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Maintenancemonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Adminmonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(Marketingmonth[x])
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"20:"+get_column_letter(col)+"27)"
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Nursingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Food)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Foodother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Housekeepingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Lifestylesother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Maintenanceother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Adminother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Marketingother)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Utilities)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = float(sum(Proptax)*(ResdaysMonth[x]/Resdays))
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"34:"+get_column_letter(col)+"43)"
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = Managementmonth[x]
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"29, "+get_column_letter(col)+"45, "+get_column_letter(col)+"47)"
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = ""
        counter += 1
        consol[get_column_letter(col)+str(counter)] = "="+get_column_letter(col)+"13-"+get_column_letter(col)+"49"


        col = col + 1
        x = x + 1








    #wb.create_sheet("Inputs")

    #Inputs = wb['Inputs']

    #Inputs = wb.active

    Inputs = wb.create_sheet("Inputs " + str(LeaseUp['Years']))  


    Inputs['A1'] = "Month"
    Inputs['A2'] = "Days in Month"
    Inputs['A3'] = ""
    Inputs['A4'] = "Perm Occupied"
    Inputs['A5'] = "Second Occupants"
    Inputs['A6'] = "Respite Occupants"
    Inputs['A7'] = ""
    Inputs['A8'] = "Resident Days"
    Inputs['A9'] = ""
    Inputs['A10'] = "Average Suite Rate"
    Inputs['A11'] = "Second Occupant Rate"
    Inputs['A12'] = "Respite Daily Rate"
    Inputs['A13'] = ""
    Inputs['A14'] = "Rental Revenue"
    Inputs['A15'] = "Second Occupant Revenue"
    Inputs['A16'] = "Respite Revenue"
    Inputs['A17'] = ""
    Inputs['A18'] = "Additional care PRD"
    Inputs['A19'] = "Other Revenue PRD"
    Inputs['A20'] = ""
    Inputs['A21'] = "Additional Care Revenue"
    Inputs['A22'] = "Other Revenue"
    Inputs['A23'] = ""
    Inputs['A24'] = "Total Revenue"
    Inputs['A25'] = ""
    Inputs['A26'] = "Additional Care Cost Percentage"
    Inputs['A27'] = "Additional Care Cost"
    Inputs['A28'] = ""
    Inputs['A29'] = "DoC Hours"
    Inputs['A30'] = "DoC Rate"
    Inputs['A31'] = "DoC Benefits"
    Inputs['A32'] = "DoC Cost"
    Inputs['A33'] = ""
    Inputs['A34'] = "RN Hours"
    Inputs['A35'] = "RN Rate"
    Inputs['A36'] = "RN Benefits"
    Inputs['A37'] = "RN Cost"
    Inputs['A38'] = ""
    Inputs['A39'] = "RPN Hours"
    Inputs['A40'] = "RPN Rate"
    Inputs['A41'] = "RPN Benefits"
    Inputs['A42'] = "RPN Cost"
    Inputs['A43'] = ""
    Inputs['A44'] = "PSW Hours"
    Inputs['A45'] = "PSW Rate"
    Inputs['A46'] = "PSW Benefits"
    Inputs['A47'] = "PSW Cost"
    Inputs['A48'] = ""
    Inputs['A49'] = "UCP Hours"
    Inputs['A50'] = "UCP Rate"
    Inputs['A51'] = "UCP Benefits"
    Inputs['A52'] = "UCP Cost"
    Inputs['A53'] = ""
    Inputs['A54'] = "Nursing Salaries"
    Inputs['A55'] = ""     
    Inputs['A56'] = "Exec Chef Hours"
    Inputs['A57'] = "Exec Chef Rate"
    Inputs['A58'] = "Exec Chef Benefits"
    Inputs['A59'] = "Exec Chef Cost"
    Inputs['A60'] = ""
    Inputs['A61'] = "Sous Chef Hours"
    Inputs['A62'] = "Sous Chef Rate"
    Inputs['A63'] = "Sous Chef Benefits"
    Inputs['A64'] = "Sous Chef Cost"
    Inputs['A65'] = ""
    Inputs['A66'] = "Cook Hours"
    Inputs['A67'] = "Cook Rate"
    Inputs['A68'] = "Cook Benefits"
    Inputs['A69'] = "Cook Cost"
    Inputs['A70'] = ""
    Inputs['A71'] = "Server Hours"
    Inputs['A72'] = "Server Rate"
    Inputs['A73'] = "Server Benefits"
    Inputs['A74'] = "Server Cost"
    Inputs['A75'] = ""
    Inputs['A76'] = "DietAide Hours"
    Inputs['A77'] = "DietAide Rate"
    Inputs['A78'] = "DietAide Benefits"
    Inputs['A79'] = "DietAide Cost"
    Inputs['A80'] = ""
    Inputs['A81'] = "Prep Cook Hours"
    Inputs['A82'] = "Prep Cook Rate"
    Inputs['A83'] = "Prep Cook Benefits"
    Inputs['A84'] = "Prep Cook Cost"
    Inputs['A85'] = ""
    Inputs['A86'] = "Breakfast Cook Hours"
    Inputs['A87'] = "Breakfast Cook Rate"
    Inputs['A88'] = "Breakfast Cook Benefits"
    Inputs['A89'] = "Breakfast Cook Cost"
    Inputs['A90'] = ""
    Inputs['A91'] = "Maitre'D Hours"
    Inputs['A92'] = "Maitre'D Rate"
    Inputs['A93'] = "Maitre'D Benefits"
    Inputs['A94'] = "Maitre'D Cost"
    Inputs['A95'] = ""
    Inputs['A96'] = "Dishwasher Hours"
    Inputs['A97'] = "Dishwasher Rate"
    Inputs['A98'] = "Dishwasher Benefits"
    Inputs['A99'] = "Dishwasher Cost"
    Inputs['A100'] = ""
    Inputs['A101'] = "Food Salaries"
    Inputs['A102'] = ""
    Inputs['A103'] = "Housekeeper Hours"
    Inputs['A104'] = "Housekeeper Rate"
    Inputs['A105'] = "Housekeeper Benefits"
    Inputs['A106'] = "Housekeeper Cost"
    Inputs['A107'] = ""
    Inputs['A108'] = "Laundry Hours"
    Inputs['A109'] = "Laundry Rate"
    Inputs['A110'] = "Laundry Benefits"
    Inputs['A111'] = "Laundry Cost"
    Inputs['A112'] = ""
    Inputs['A113'] = "Housekeeping Salaries"    
    Inputs['A114'] = ""
    Inputs['A115'] = "Maintenance Manager Hours"
    Inputs['A116'] = "Maintenance Manager Rate"
    Inputs['A117'] = "Maintenance Manager Benefits"
    Inputs['A118'] = "Maintenance Manager Cost"
    Inputs['A119'] = ""
    Inputs['A120'] = "Maintenance Assistant Hours"
    Inputs['A121'] = "Maintenance Assistant Rate"
    Inputs['A122'] = "Maintenance Assistant Benefits"
    Inputs['A123'] = "Maintenance Assistant Cost"
    Inputs['A124'] = ""
    Inputs['A125'] = "Maintenance Salaries"
    Inputs['A126'] = ""
    Inputs['A127'] = "Lifestyle Manager Hours"
    Inputs['A128'] = "Lifestyle Manager Rate"
    Inputs['A129'] = "Lifestyle Manager Benefits"
    Inputs['A130'] = "Lifestyle Manager Cost"
    Inputs['A131'] = ""
    Inputs['A132'] = "Lifestyle Assistant Hours"
    Inputs['A133'] = "Lifestyle Assistant Rate"
    Inputs['A134'] = "Lifestyle Assistant Benefits"
    Inputs['A135'] = "Lifestyle Assistant Cost"
    Inputs['A136'] = ""
    Inputs['A137'] = "Rec Therapist Hours"
    Inputs['A138'] = "Rec Therapist Rate"
    Inputs['A139'] = "Rec Therapist Benefits"
    Inputs['A140'] = "Rec Therapist Cost"
    Inputs['A141'] = ""
    Inputs['A142'] = "Driver Hours"
    Inputs['A143'] = "Driver Rate"
    Inputs['A144'] = "Driver Benefits"
    Inputs['A145'] = "Driver Cost"
    Inputs['A146'] = ""
    Inputs['A147'] = "Lifestyles Salaries"
    Inputs['A148'] = ""
    Inputs['A149'] = "Marketer Hours"
    Inputs['A150'] = "Marketer Rate"
    Inputs['A151'] = "Marketer Benefits"
    Inputs['A152'] = "Marketer Cost"
    Inputs['A153'] = ""
    Inputs['A154'] = "Marketing Salaries"
    Inputs['A155'] = ""
    Inputs['A156'] = "ED Hours"
    Inputs['A157'] = "ED Rate"
    Inputs['A158'] = "ED Benefits"
    Inputs['A159'] = "ED Cost"
    Inputs['A160'] = ""
    Inputs['A161'] = "Office Manager Hours"
    Inputs['A162'] = "Office Manager Rate"
    Inputs['A163'] = "Office Manager Benefits"
    Inputs['A164'] = "Office Manager Cost"
    Inputs['A165'] = ""
    Inputs['A166'] = "Concierge Hours"
    Inputs['A167'] = "Concierge Rate"
    Inputs['A168'] = "Concierge Benefits"
    Inputs['A169'] = "Concierge Cost"
    Inputs['A170'] = ""
    Inputs['A171'] = "Administration Salaries"
    Inputs['A172'] = ""
    Inputs['A173'] = "Total Salaries and Wages"
    Inputs['A174'] = ""
    Inputs['A175'] = "Nursing Other PRD"
    Inputs['A176'] = "Nursing Other Expenses"
    Inputs['A177'] = ""
    Inputs['A178'] = "Food Cost PRD"
    Inputs['A179'] = "Food Cost"
    Inputs['A180'] = ""
    Inputs['A181'] = "Food - Other PRD"
    Inputs['A182'] = "Food - Other Cost"
    Inputs['A183'] = ""
    Inputs['A184'] = "Housekeeping Other PRD"
    Inputs['A185'] = "Housekeeping Cost"
    Inputs['A186'] = ""
    Inputs['A187'] = "Lifestyle Other PRD"
    Inputs['A188'] = "Lifestyle Cost"
    Inputs['A189'] = ""
    Inputs['A190'] = "Maintenance Other PRD"
    Inputs['A191'] = "Maintenance Cost"
    Inputs['A192'] = ""
    Inputs['A193'] = "Admin Other PRD"
    Inputs['A194'] = "Admin Cost"
    Inputs['A195'] = ""
    Inputs['A196'] = "Marketing Other PRD"
    Inputs['A197'] = "Marketing Cost"
    Inputs['A198'] = ""
    Inputs['A199'] = "Utilities PRD"
    Inputs['A200'] = "Utilities Cost"
    Inputs['A201'] = ""
    Inputs['A202'] = "Property Tax PRD"
    Inputs['A203'] = "Property Tax Cost"
    Inputs['A204'] = ""
    Inputs['A205'] = "Total Other Expenses"
    Inputs['A206'] = ""
    Inputs['A207'] = "Management Fee Percentage"
    Inputs['A208'] = "Management Fee"
    Inputs['A209'] = ""
    Inputs['A210'] = "Net Operating Income"


    x = 0

    while x < 12:

        counter = 1


        Inputs[Column[x]+str(counter)] = Month[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = DaysMonth[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Permoccupied
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Secoccupied
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Respoccupied
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "=("+str(Column[x])+"2*"+str(Column[x])+"4)+("+str(Column[x])+"2*"+str(Column[x])+"5)+("+str(Column[x])+"2*"+str(Column[x])+"6)"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = AvgRate[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Input['SecRate']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Input['RespRate']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"4*"+str(Column[x])+"10"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"5*"+str(Column[x])+"11"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"6*"+str(Column[x])+"2*"+str(Column[x])+"12"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Addcare']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Otherincome']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"18"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"19"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"14+"+str(Column[x])+"15+"+str(Column[x])+"16+"+str(Column[x])+"21+"+str(Column[x])+"22"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Input['Addcarecost']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"21*"+str(Column[x])+"26"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Doc[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Doc[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x)) 
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"29*"+str(Column[x])+"30*"+str(Column[x])+"31"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = RN[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = RN[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"34*"+str(Column[x])+"35*"+str(Column[x])+"36"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = RPN[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = RPN[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"39*"+str(Column[x])+"40*"+str(Column[x])+"41"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PSW[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PSW[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"44*"+str(Column[x])+"45*"+str(Column[x])+"46"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = UCP[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = UCP[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"49*"+str(Column[x])+"50*"+str(Column[x])+"51"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"32+"+str(Column[x])+"37+"+str(Column[x])+"42+"+str(Column[x])+"47+"+str(Column[x])+"52"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ExecChef[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ExecChef[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"56*"+str(Column[x])+"57*"+str(Column[x])+"58"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Sous[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Sous[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"61*"+str(Column[x])+"62*"+str(Column[x])+"63"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Cook[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Cook[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"66*"+str(Column[x])+"67*"+str(Column[x])+"68"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Server[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Server[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"71*"+str(Column[x])+"72*"+str(Column[x])+"73"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Dietaide[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Dietaide[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"76*"+str(Column[x])+"77*"+str(Column[x])+"78"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Prepcook[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Prepcook[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"81*"+str(Column[x])+"82*"+str(Column[x])+"83"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Breakcook[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Breakcook[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"86*"+str(Column[x])+"87*"+str(Column[x])+"88"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maitred[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maitred[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"91*"+str(Column[x])+"92*"+str(Column[x])+"93"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Dishwasher[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Dishwasher[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"96*"+str(Column[x])+"97*"+str(Column[x])+"98"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"59+"+str(Column[x])+"64+"+str(Column[x])+"69+"+str(Column[x])+"74+"+str(Column[x])+"79+"+str(Column[x])+"84+"+str(Column[x])+"89+"+str(Column[x])+"94+"+str(Column[x])+"99"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Housekeeper[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Housekeeper[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"103*"+str(Column[x])+"104*"+str(Column[x])+"105"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Laundry[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Laundry[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"108*"+str(Column[x])+"109*"+str(Column[x])+"110"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"106+"+str(Column[x])+"111"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maintmanager[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maintmanager[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"115*"+str(Column[x])+"116*"+str(Column[x])+"117"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maintassist[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Maintassist[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"120*"+str(Column[x])+"121*"+str(Column[x])+"122"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"118+"+str(Column[x])+"123"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Lifestylemanager[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Lifestylemanager[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"127*"+str(Column[x])+"128*"+str(Column[x])+"129"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Lifestyleassist[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Lifestyleassist[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"132*"+str(Column[x])+"133*"+str(Column[x])+"134"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Rectherapist[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Rectherapist[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"137*"+str(Column[x])+"138*"+str(Column[x])+"139"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Driver[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Driver[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"142*"+str(Column[x])+"143*"+str(Column[x])+"144"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"130+"+str(Column[x])+"135+"+str(Column[x])+"140+"+str(Column[x])+"145"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Marketer[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Marketer[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"149*"+str(Column[x])+"150*"+str(Column[x])+"151"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"152"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ED[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ED[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"156*"+str(Column[x])+"157*"+str(Column[x])+"158"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Officemanager[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Officemanager[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"161*"+str(Column[x])+"162*"+str(Column[x])+"163"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Concierge[0]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Concierge[1] * ((1+(((1+Input['Staffinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = MonthBenefits[x]
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"166*"+str(Column[x])+"167*"+str(Column[x])+"168"+"*("+str(DaysMonth[x]/14)+")"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"159+"+str(Column[x])+"164+"+str(Column[x])+"169"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"54+"+str(Column[x])+"101+"+str(Column[x])+"113+"+str(Column[x])+"125+"+str(Column[x])+"147+"+str(Column[x])+"154+"+str(Column[x])+"171+"+str(Column[x])+"27"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Nursing'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"175"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Foodcost'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"178"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Foodother'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"181"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Housekeeping'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"184"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Lifestyles'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"187"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Maintenance'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"190"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Admin'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"193"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Marketing'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"196"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Utility'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"199"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = PRD['Proptax'] * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(x))
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"202"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"176+"+str(Column[x])+"179+"+str(Column[x])+"182+"+str(Column[x])+"185+"+str(Column[x])+"188+"+str(Column[x])+"191+"+str(Column[x])+"194+"+str(Column[x])+"197+"+str(Column[x])+"200+"+str(Column[x])+"203"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = Input['Mgmt']
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24*"+str(Column[x])+"207"
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = ""
        counter = counter + 1
        Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24-"+str(Column[x])+"205-"+str(Column[x])+"208-"+str(Column[x])+"173"


        x = x + 1




def leaseupcalc():

    #Initial Variables

    global consol
    global col

    CurrentYear = Input['Year'] - (LeaseUp['Years'] - 1)

    Year = 1

    col = 4


    AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ResdaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    DaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthSec = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Resdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 


    Permoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Secoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Respoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabResdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthAdd = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthOther = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthResp = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



    StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabPermoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabSecoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabRespoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Addcare = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Nursingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Food = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Foodother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylesother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintenanceother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Adminother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketingother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Utilities = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Proptax = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Managementfee = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Totalother = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



    Permrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Secrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Resprevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Carerevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Otherrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Totalrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    MonthBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StatPercent = Input['Stat']

    Docmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

    RNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    RPNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    PSWmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    UCPmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    ExecChefmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Sousmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Cookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Servermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dietaidemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Prepcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Breakcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maitredmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dishwashermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Laundrymonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintmanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestyleassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Rectherapistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Drivermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    EDmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Officemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Conciergemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    Nursingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Foodmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeepingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintenancemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestylemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Marketingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Adminmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Managementmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    ManagerBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    PSWhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Cookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Serverhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Dietaidehours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Prepcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Breakcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Housekeeperhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Maintassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    Lifestyleassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


    #Straight line lease up interval

    Int = (Input['Suitecount']-LeaseUp['m1'])*Input['Permocc']/(LeaseUp['Years']-1)/12

    #Variables required for stable res days calcs        

    StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

    StabPermoccupied = Input['Suitecount']*Input['Permocc']

    StabSecoccupied = StabPermoccupied*Input['Secocc']

    StabRespoccupied = Input['Respocc']

    Leapyear = Input['Year']

    if Input['Startmonth'] == 'Jan' or 'Feb':

        Leapyear = Leapyear

    else:

        Leapyear = Leapyear + 1

    print("Checking Leap Year " + str(Leapyear))



    #Calculating the stable resident days to compare to current res days for expense during lease up calcs

    if Leapyear % 4 == 0:


        StabResDays = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 366

        StabResDaysMonth[MonthNo[0]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[1]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 29

        StabResDaysMonth[MonthNo[2]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[3]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[4]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[5]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[6]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[7]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[8]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[9]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[10]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[11]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31




        StabDaysMonth[MonthNo[0]] = 31

        StabDaysMonth[MonthNo[1]] = 29

        StabDaysMonth[MonthNo[2]] = 31

        StabDaysMonth[MonthNo[3]] = 30

        StabDaysMonth[MonthNo[4]] = 31

        StabDaysMonth[MonthNo[5]] = 30

        StabDaysMonth[MonthNo[6]] = 31

        StabDaysMonth[MonthNo[7]] = 31

        StabDaysMonth[MonthNo[8]] = 30

        StabDaysMonth[MonthNo[9]] = 31

        StabDaysMonth[MonthNo[10]] = 30

        StabDaysMonth[MonthNo[11]] = 31


    else:



        StabResDays = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 365

        StabResDaysMonth[MonthNo[0]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[1]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 28

        StabResDaysMonth[MonthNo[2]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[3]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[4]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[5]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[6]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[7]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[8]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[9]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31

        StabResDaysMonth[MonthNo[10]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 30

        StabResDaysMonth[MonthNo[11]] = (StabPermoccupied + StabSecoccupied + StabRespoccupied) * 31



        StabDaysMonth[MonthNo[0]] = 31

        StabDaysMonth[MonthNo[1]] = 28

        StabDaysMonth[MonthNo[2]] = 31

        StabDaysMonth[MonthNo[3]] = 30

        StabDaysMonth[MonthNo[4]] = 31

        StabDaysMonth[MonthNo[5]] = 30

        StabDaysMonth[MonthNo[6]] = 31

        StabDaysMonth[MonthNo[7]] = 31

        StabDaysMonth[MonthNo[8]] = 30

        StabDaysMonth[MonthNo[9]] = 31

        StabDaysMonth[MonthNo[10]] = 30

        StabDaysMonth[MonthNo[11]] = 31





    for i in range(LeaseUp['Years']-1):


        #[::-1]



        AvgRate[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthRent[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthResp[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthSec[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        ResdaysMonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        DaysMonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthAdd[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthOther[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Resdays[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabDaysMonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Addcare[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Nursingother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Food[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Foodother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepingother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylesother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintenanceother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Adminother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketingother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Utilities[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Proptax[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Managementfee[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Totalother[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Managementmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        PSWhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Cookhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Serverhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dietaidehours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Prepcookhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Breakcookhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeeperhours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintassisthours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestyleassisthours[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



        z = 0

        #Revenue Calculations



        #this is the straight line lease up


        if LeaseUp['FillType'] == 'StraightLine':


            if i == 0:

                Permoccupied[i] = [LeaseUp['m1'], LeaseUp['m1']+Int, LeaseUp['m1']+(Int*2), LeaseUp['m1']+(Int*3), LeaseUp['m1']+(Int*4), LeaseUp['m1']+(Int*5), LeaseUp['m1']+(Int*6), LeaseUp['m1']+(Int*7), LeaseUp['m1']+(Int*8), LeaseUp['m1']+(Int*9), LeaseUp['m1']+(Int*10), LeaseUp['m1']+(Int*11)]

                print(Permoccupied[i])


            elif i == 1:

                print(Permoccupied[i-1])

                Permoccupied[i] = [Permoccupied[i-1][11]+Int, Permoccupied[i-1][11]+Int*2, Permoccupied[i-1][11]+Int*3, Permoccupied[i-1][11]+Int*4, Permoccupied[i-1][11]+Int*5, Permoccupied[i-1][11]+Int*6, Permoccupied[i-1][11]+Int*7, Permoccupied[i-1][11]+Int*8, Permoccupied[i-1][11]+Int*9, Permoccupied[i-1][11]+Int*10, Permoccupied[i-1][11]+Int*11, Permoccupied[i-1][11]+Int*12]    



            else:

                print(Permoccupied[i-1])

                Permoccupied[i] = [Permoccupied[i-1][11]+Int, Permoccupied[i-1][11]+Int*2, Permoccupied[i-1][11]+Int*3, Permoccupied[i-1][11]+Int*4, Permoccupied[i-1][11]+Int*5, Permoccupied[i-1][11]+Int*6, Permoccupied[i-1][11]+Int*7, Permoccupied[i-1][11]+Int*8, Permoccupied[i-1][11]+Int*9, Permoccupied[i-1][11]+Int*10, Permoccupied[i-1][11]+Int*11, Permoccupied[i-1][11]+Int*12]    



        #Custom Lease Up

        elif LeaseUp['FillType'] == 'Custom':



            if i == 0:

                Permoccupied[i] = [LeaseUp['m1'], LeaseUp['m2'], LeaseUp['m3'], LeaseUp['m4'], LeaseUp['m5'], LeaseUp['m6'], LeaseUp['m7'], LeaseUp['m8'], LeaseUp['m9'], LeaseUp['m10'], LeaseUp['m11'], LeaseUp['m12']]




            elif i == 1:

                Permoccupied[i] = [LeaseUp['m13'], LeaseUp['m14'], LeaseUp['m15'], LeaseUp['m16'], LeaseUp['m17'], LeaseUp['m18'], LeaseUp['m19'], LeaseUp['m20'], LeaseUp['m21'], LeaseUp['m22'], LeaseUp['m23'], LeaseUp['m24']]



            elif i == 2:

                Permoccupied[i] = [LeaseUp['m25'], LeaseUp['m26'], LeaseUp['m27'], LeaseUp['m28'], LeaseUp['m29'], LeaseUp['m30'], LeaseUp['m31'], LeaseUp['m32'], LeaseUp['m33'], LeaseUp['m34'], LeaseUp['m35'], LeaseUp['m36']]



            elif i == 3:

                Permoccupied[i] = [LeaseUp['m37'], LeaseUp['m38'], LeaseUp['m39'], LeaseUp['m40'], LeaseUp['m41'], LeaseUp['m42'], LeaseUp['m43'], LeaseUp['m44'], LeaseUp['m45'], LeaseUp['m46'], LeaseUp['m47'], LeaseUp['m48']]



            else:

                #This is a placeholder, currently can only handle a 4 year lease up (5 years including the stable year)
                Permoccupied[i] = [LeaseUp['m37'], LeaseUp['m38'], LeaseUp['m39'], LeaseUp['m40'], LeaseUp['m41'], LeaseUp['m42'], LeaseUp['m43'], LeaseUp['m44'], LeaseUp['m45'], LeaseUp['m46'], LeaseUp['m47'], LeaseUp['m48']]



        else:

            print("FillType Error")




        Secoccupied[i] = [Permoccupied[i][0]*Input['Secocc'], Permoccupied[i][1]*Input['Secocc'], Permoccupied[i][2]*Input['Secocc'], Permoccupied[i][3]*Input['Secocc'], Permoccupied[i][4]*Input['Secocc'], Permoccupied[i][5]*Input['Secocc'], Permoccupied[i][6]*Input['Secocc'], Permoccupied[i][7]*Input['Secocc'], Permoccupied[i][8]*Input['Secocc'], Permoccupied[i][9]*Input['Secocc'], Permoccupied[i][10]*Input['Secocc'], Permoccupied[i][11]*Input['Secocc']]


        Respoccupied[i] = [Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc'], Input['Respocc']]



        #Days in month and resdays in month checking if leap year

        print("Leap Year Check2")

        print(str(Leapyear - LeaseUp['Years'] + i + 1))

        Yeardays = 365


        if (Leapyear - LeaseUp['Years'] + i + 1) % 4 == 0:


            Yeardays = 366

            Resdays[i] = (sum(Permoccupied[i]) + sum(Secoccupied[i]) + sum(Respoccupied[i])) * 12

            ResdaysMonth[i][MonthNo[0]] = (Permoccupied[i][MonthNo[0]] + Secoccupied[i][MonthNo[0]] + Respoccupied[i][MonthNo[0]]) * 31

            ResdaysMonth[i][MonthNo[1]] = (Permoccupied[i][MonthNo[1]] + Secoccupied[i][MonthNo[1]] + Respoccupied[i][MonthNo[1]]) * 29

            ResdaysMonth[i][MonthNo[2]] = (Permoccupied[i][MonthNo[2]] + Secoccupied[i][MonthNo[2]] + Respoccupied[i][MonthNo[2]]) * 31

            ResdaysMonth[i][MonthNo[3]] = (Permoccupied[i][MonthNo[3]] + Secoccupied[i][MonthNo[3]] + Respoccupied[i][MonthNo[3]]) * 30

            ResdaysMonth[i][MonthNo[4]] = (Permoccupied[i][MonthNo[4]] + Secoccupied[i][MonthNo[4]] + Respoccupied[i][MonthNo[4]]) * 31

            ResdaysMonth[i][MonthNo[5]] = (Permoccupied[i][MonthNo[5]] + Secoccupied[i][MonthNo[5]] + Respoccupied[i][MonthNo[5]]) * 30

            ResdaysMonth[i][MonthNo[6]] = (Permoccupied[i][MonthNo[6]] + Secoccupied[i][MonthNo[6]] + Respoccupied[i][MonthNo[6]]) * 31

            ResdaysMonth[i][MonthNo[7]] = (Permoccupied[i][MonthNo[7]] + Secoccupied[i][MonthNo[7]] + Respoccupied[i][MonthNo[7]]) * 31

            ResdaysMonth[i][MonthNo[8]] = (Permoccupied[i][MonthNo[8]] + Secoccupied[i][MonthNo[8]] + Respoccupied[i][MonthNo[8]]) * 30

            ResdaysMonth[i][MonthNo[9]] = (Permoccupied[i][MonthNo[9]] + Secoccupied[i][MonthNo[9]] + Respoccupied[i][MonthNo[9]]) * 31

            ResdaysMonth[i][MonthNo[10]] = (Permoccupied[i][MonthNo[10]] + Secoccupied[i][MonthNo[10]] + Respoccupied[i][MonthNo[10]]) * 30

            ResdaysMonth[i][MonthNo[11]] = (Permoccupied[i][MonthNo[11]] + Secoccupied[i][MonthNo[11]] + Respoccupied[i][MonthNo[11]]) * 31



            DaysMonth[i][MonthNo[0]] = 31

            DaysMonth[i][MonthNo[1]] = 29

            DaysMonth[i][MonthNo[2]] = 31

            DaysMonth[i][MonthNo[3]] = 30

            DaysMonth[i][MonthNo[4]] = 31

            DaysMonth[i][MonthNo[5]] = 30

            DaysMonth[i][MonthNo[6]] = 31

            DaysMonth[i][MonthNo[7]] = 31

            DaysMonth[i][MonthNo[8]] = 30

            DaysMonth[i][MonthNo[9]] = 31

            DaysMonth[i][MonthNo[10]] = 30

            DaysMonth[i][MonthNo[11]] = 31

        else:

            Yeardays = 365

            Resdays[i] = (sum(Permoccupied[i]) + sum(Secoccupied[i]) + sum(Respoccupied[i])) * 12

            ResdaysMonth[i][MonthNo[0]] = (Permoccupied[i][MonthNo[0]] + Secoccupied[i][MonthNo[0]] + Respoccupied[i][MonthNo[0]]) * 31

            ResdaysMonth[i][MonthNo[1]] = (Permoccupied[i][MonthNo[1]] + Secoccupied[i][MonthNo[1]] + Respoccupied[i][MonthNo[1]]) * 28

            ResdaysMonth[i][MonthNo[2]] = (Permoccupied[i][MonthNo[2]] + Secoccupied[i][MonthNo[2]] + Respoccupied[i][MonthNo[2]]) * 31

            ResdaysMonth[i][MonthNo[3]] = (Permoccupied[i][MonthNo[3]] + Secoccupied[i][MonthNo[3]] + Respoccupied[i][MonthNo[3]]) * 30

            ResdaysMonth[i][MonthNo[4]] = (Permoccupied[i][MonthNo[4]] + Secoccupied[i][MonthNo[4]] + Respoccupied[i][MonthNo[4]]) * 31

            ResdaysMonth[i][MonthNo[5]] = (Permoccupied[i][MonthNo[5]] + Secoccupied[i][MonthNo[5]] + Respoccupied[i][MonthNo[5]]) * 30

            ResdaysMonth[i][MonthNo[6]] = (Permoccupied[i][MonthNo[6]] + Secoccupied[i][MonthNo[6]] + Respoccupied[i][MonthNo[6]]) * 31

            ResdaysMonth[i][MonthNo[7]] = (Permoccupied[i][MonthNo[7]] + Secoccupied[i][MonthNo[7]] + Respoccupied[i][MonthNo[7]]) * 31

            ResdaysMonth[i][MonthNo[8]] = (Permoccupied[i][MonthNo[8]] + Secoccupied[i][MonthNo[8]] + Respoccupied[i][MonthNo[8]]) * 30

            ResdaysMonth[i][MonthNo[9]] = (Permoccupied[i][MonthNo[9]] + Secoccupied[i][MonthNo[9]] + Respoccupied[i][MonthNo[9]]) * 31

            ResdaysMonth[i][MonthNo[10]] = (Permoccupied[i][MonthNo[10]] + Secoccupied[i][MonthNo[10]] + Respoccupied[i][MonthNo[10]]) * 30

            ResdaysMonth[i][MonthNo[11]] = (Permoccupied[i][MonthNo[11]] + Secoccupied[i][MonthNo[11]] + Respoccupied[i][MonthNo[11]]) * 31



            DaysMonth[i][MonthNo[0]] = 31

            DaysMonth[i][MonthNo[1]] = 28

            DaysMonth[i][MonthNo[2]] = 31

            DaysMonth[i][MonthNo[3]] = 30

            DaysMonth[i][MonthNo[4]] = 31

            DaysMonth[i][MonthNo[5]] = 30

            DaysMonth[i][MonthNo[6]] = 31

            DaysMonth[i][MonthNo[7]] = 31

            DaysMonth[i][MonthNo[8]] = 30

            DaysMonth[i][MonthNo[9]] = 31

            DaysMonth[i][MonthNo[10]] = 30

            DaysMonth[i][MonthNo[11]] = 31







        z = 0

        while z < 12:

            if i == 0:


                AvgRate[i][z] = (Input['Rate']/((1+Input['Rentinc'])**(LeaseUp['Years']-2)))/((1+(((1+Input['Rentinc'])**(1/12))-1)))

                MonthRent[i][z] = AvgRate[i][z]*Permoccupied[i][z]

                MonthSec[i][z] = Input['SecRate']*Secoccupied[i][z]

                MonthResp[i][z] = Input['RespRate'] * Input['Respocc'] * DaysMonth[i][z]

                #Add Rent increases here

                MonthAdd[i][z] = PRD['Addcare'] * ResdaysMonth[i][z]

                MonthOther[i][z] = PRD['Otherincome'] * ResdaysMonth[i][z]

                #Can be worked on, for now percentage of stable works

                #Serverhours[i][z] = (Permoccupied[i][z]+Secoccupied[i][z]+Respoccupied[i][z])/20*105

                #Housekeeperhours[i][z] = (Permoccupied[i][z])*5.5


##            elif i == 1:
##                
##
##                AvgRate[i][z] = AvgRate[i-1][11]*(1+(((1+Input['Rentinc'])**(1/12))-1)*(z))
##
##                #AvgRate[i][z] = AvgRate[i-1][11]*(1+(Input['Rentinc']/11.25*(z)))
##
##                MonthRent[i][z] = AvgRate[i][z]*Permoccupied[i][z]
##
##                MonthSec[i][z] = Input['SecRate']*Secoccupied[i][z]
##
##                MonthResp[i][z] = Input['RespRate'] * Input['Respocc'] * DaysMonth[i][z]
##
##                #Add Rent increases here
##
##                MonthAdd[i][z] = PRD['Addcare'] * ResdaysMonth[i][z]
##
##                MonthOther[i][z] = PRD['Otherincome'] * ResdaysMonth[i][z]
##
##                #Serverhours[i][z] = (Permoccupied[i][z]+Secoccupied[i][z]+Respoccupied[i][z])/20*105
##
##                #Housekeeperhours[i][z] = (Permoccupied[i][z])*5.5
##
##
##    

            else:


                #AvgRate[i][z] = AvgRate[i-1][11]*(1+(((1+Input['Rentinc'])**(1/12))-1)*(z+1))

                if i == 1 and z == 0:

                    AvgRate[i][z] = AvgRate[i-1][11]*((1+(((1+Input['Rentinc'])**(1/12))-1)))


                elif z == 0:

                    AvgRate[i][z] = AvgRate[i-1][11]*((1+(((1+Input['Rentinc'])**(1/12))-1)))


                else:

                    AvgRate[i][z] = AvgRate[i][z-1]*((1+(((1+Input['Rentinc'])**(1/12))-1)))





                #Old, bad way of calculating average rate, laugh at this for posterity HAHAHA

                #AvgRate[i][z] = AvgRate[i-1][11]*(1+(Input['Rentinc']/11.25*(z)))

                MonthRent[i][z] = AvgRate[i][z]*Permoccupied[i][z]

                MonthSec[i][z] = Input['SecRate']*Secoccupied[i][z]

                MonthResp[i][z] = Input['RespRate'] * Input['Respocc'] * DaysMonth[i][z]

                #Add Rent increases here

                MonthAdd[i][z] = PRD['Addcare'] * ResdaysMonth[i][z]

                MonthOther[i][z] = PRD['Otherincome'] * ResdaysMonth[i][z]

                #Serverhours[i][z] = (Permoccupied[i][z]+Secoccupied[i][z]+Respoccupied[i][z])/20*105

                #Housekeeperhours[i][z] = (Permoccupied[i][z])*5.5


            z = z + 1

        Permrevenue[i] = sum(MonthRent[i])

        Secrevenue[i] = sum(Secoccupied[i]) * Input['SecRate']

        Resprevenue[i] = sum(Respoccupied[i]) * Input['RespRate'] *Yeardays/12

        Carerevenue[i] = sum(MonthAdd[i])

        Otherrevenue[i] = sum(MonthOther[i])


        Totalrevenue[i] = Permrevenue[i] + Secrevenue[i] + Resprevenue[i] + Carerevenue[i] + Otherrevenue[i]




        #Other Expense Calculations

        z = 0
        y = 11


        while z < 12:

            if i == 0:


                Addcare[i][z] = Input['Addcarecost'] * MonthAdd[i][z]

                #Old calc, flat in first year

                #Nursingother[i][z] = PRD['Nursing'] * StabResDaysMonth[z] / ((1+Input['Otherinc'])**(LeaseUp['Years']-1))

                Nursingother[i][z] = PRD['Nursing'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Food[i][z] = PRD['Foodcost'] * ResdaysMonth[i][z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Foodother[i][z] = PRD['Foodother'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Housekeepingother[i][z] = PRD['Housekeeping'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Lifestylesother[i][z] = PRD['Lifestyles'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Maintenanceother[i][z] = PRD['Maintenance'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Adminother[i][z] = PRD['Admin'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                #Marketing half on stable

                Marketingother[i][z] = PRD['Marketing'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))*2

                #85% of utilities 

                Utilities[i][z] = PRD['Utility'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))*.85

                Proptax[i][z] = PRD['Proptax'] * StabResDaysMonth[z] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))


#OLD CALC   


##                Addcare[i][z] = Input['Addcarecost'] * MonthAdd[i][z]
##
##                Nursingother[i][z] = PRD['Nursing'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Food[i][z] = PRD['Foodcost'] * ResdaysMonth[i][z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Foodother[i][z] = PRD['Foodother'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Housekeepingother[i][z] = PRD['Housekeeping'] * ResdaysMonth[i][z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Lifestylesother[i][z] = PRD['Lifestyles'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Maintenanceother[i][z] = PRD['Maintenance'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Adminother[i][z] = PRD['Admin'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))
##
##                Marketingother[i][z] = PRD['Marketing'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))*2
##
##                Utilities[i][z] = PRD['Utility'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))*.85
##
##                Proptax[i][z] = PRD['Proptax'] * StabResDaysMonth[z] /(1+((LeaseUp['Years']-2)*Input['Otherinc']))


            else:


                Addcare[i][z] = Input['Addcarecost'] * MonthAdd[i][z]

                Nursingother[i][z] = PRD['Nursing'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Food[i][z] = PRD['Foodcost'] * ResdaysMonth[i][z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))                                                     

                Foodother[i][z] = PRD['Foodother'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Housekeepingother[i][z] = PRD['Housekeeping'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Lifestylesother[i][z] = PRD['Lifestyles'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Maintenanceother[i][z] = PRD['Maintenance'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Adminother[i][z] = PRD['Admin'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Marketingother[i][z] = PRD['Marketing'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))*2 

                Utilities[i][z] = PRD['Utility'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))

                Proptax[i][z] = PRD['Proptax'] * StabResDaysMonth[z]/ ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-z))



##                Addcare[i][z] = Input['Addcarecost'] * MonthAdd[i][z]
##
##                Nursingother[i][z] = PRD['Nursing'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Food[i][z] = PRD['Foodcost'] * ResdaysMonth[i][z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Foodother[i][z] = PRD['Foodother'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Housekeepingother[i][z] = PRD['Housekeeping'] * ResdaysMonth[i][z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Lifestylesother[i][z] = PRD['Lifestyles'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Maintenanceother[i][z] = PRD['Maintenance'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Adminother[i][z] = PRD['Admin'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Marketingother[i][z] = PRD['Marketing'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y)))*2 
##
##                Utilities[i][z] = PRD['Utility'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y))) 
##
##                Proptax[i][z] = PRD['Proptax'] * StabResDaysMonth[z]/(1+(Input['Otherinc']/11.25*(y)))  



            if (Input['Mgmt'] * (MonthRent[i][z] + MonthSec[i][z] + (Resprevenue[i]/12) + MonthAdd[i][z] + MonthOther[i][z])) < Input['MinMgmt']:

                Managementmonth[i][z] = Input['MinMgmt']

            else:

                Managementmonth[i][z] = Input['Mgmt'] * (MonthRent[i][z] + MonthSec[i][z] + MonthResp[i][z] + MonthAdd[i][z] + MonthOther[i][z])







            Totalother[i][z] = Nursingother[i] + Food[i] + Foodother[i] + Housekeepingother[i] + Lifestylesother[i] + Maintenanceother[i] + Adminother[i] + Marketingother[i] + Utilities[i] + Proptax[i] + Managementfee[i]                                      


            z = z + 1
            y = y - 1






        #Staffing Expense Calculations


        MonthBenefits[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
        ManagerBenefits[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



        #Stat Holiday pay as percentage of gross pay

        StatPercent = Input['Stat']

        s = 0

        while s < 12:

            MonthBenefits[i][s] = (1+Input['Benefits']+(StatHoliday[s]*StatPercent))
            ManagerBenefits[i][s] = (1+(Input['Benefits']+Input['RRSP']-Input['Vac']))

            s = s + 1


        #Monthly Staffing Cost


        Docmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

        RNmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        RPNmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        PSWmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        UCPmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        ExecChefmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Sousmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Cookmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Servermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dietaidemonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Prepcookmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Breakcookmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maitredmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dishwashermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Laundrymonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintmanagermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintassistmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemanagermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestyleassistmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Rectherapistmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Drivermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        EDmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Officemanagermonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Conciergemonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        Nursingmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Foodmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepingmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintenancemonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketingmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Adminmonth[i] = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]













        #need to take away vacation pay from managers (stat done)

        z = 11        

        #if i == 0 and (LeaseUp['Years']-2) > 0:

        if i == 0:

            for y in range(len(Docmonth[i])):

                #(Input['Rate']/((1+Input['Rentinc'])**(LeaseUp['Years']-2)))


                Docmonth[i][y] = Doc[0] * Doc[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                RNmonth[i][y] = RN[0] * RN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                RPNmonth[i][y] = RPN[0] * RPN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                PSWmonth[i][y] = PSW[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * PSW[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                UCPmonth[i][y] = UCP[0] * UCP[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                ExecChefmonth[i][y] = ExecChef[0] * ExecChef[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Sousmonth[i][y] = Sous[0] * Sous[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Cookmonth[i][y] = Cook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Cook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                #Servermonth[i][y] = Serverhours[i][y] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+((LeaseUp['Years']-2)*Input['Staffinc']))

                Servermonth[i][y] = Server[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Dietaidemonth[i][y] = Dietaide[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Dietaide[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Prepcookmonth[i][y] = Prepcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Prepcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Breakcookmonth[i][y] = Breakcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Breakcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Maitredmonth[i][y] = Maitred[0] * Maitred[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Dishwashermonth[i][y] = Dishwasher[0] * Dishwasher[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))




                #Housekeepermonth[i][y] = Housekeeper[i][y] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+((LeaseUp['Years']-2)*Input['Staffinc']))


                Housekeepermonth[i][y] = Housekeeper[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Laundrymonth[i][y] = Laundry[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Laundry[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                Maintmanagermonth[i][y] = Maintmanager[0] * Maintmanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Maintassistmonth[i][y] = Maintassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Maintassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                Lifestylemanagermonth[i][y] = Lifestylemanager[0] * Lifestylemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Lifestyleassistmonth[i][y] = Lifestyleassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11] * Lifestyleassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Rectherapistmonth[i][y] = Rectherapist[0] * Rectherapist[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Drivermonth[i][y] = Driver[0] * Driver[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                Marketermonth[i][y] = Marketer[0] * Marketer[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                EDmonth[i][y] = ED[0] * ED[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Officemanagermonth[i][y] = Officemanager[0] * Officemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Conciergemonth[i][y] = Concierge[0] * Concierge[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                Nursingmonth[i][y] = Docmonth[i][y] + RNmonth[i][y] + RPNmonth[i][y] + PSWmonth[i][y] + UCPmonth[i][y]

                Foodmonth[i][y] = ExecChefmonth[i][y] + Sousmonth[i][y] + Cookmonth[i][y] + Servermonth[i][y] + Dietaidemonth[i][y] + Prepcookmonth[i][y] + Breakcookmonth[i][y] + Maitredmonth[i][y] + Dishwashermonth[i][y] 

                Housekeepingmonth[i][y] = Housekeepermonth[i][y] + Laundrymonth[i][y]

                Maintenancemonth[i][y] = Maintmanagermonth[i][y] + Maintassistmonth[i][y]

                Lifestylemonth[i][y] = Lifestylemanagermonth[i][y] + Lifestyleassistmonth[i][y] + Rectherapistmonth[i][y] + Drivermonth[i][y]

                Marketingmonth[i][y] = Marketermonth[i][y]

                Adminmonth[i][y] = EDmonth[i][y] + Officemanagermonth[i][y] + Conciergemonth[i][y]



                s = s + 1     




        else:

            for y in range(len(Docmonth[i])):



##                Docmonth[i][y] = Doc[0] * Doc[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(z))) 
##
##                RNmonth[i][y] = RN[0] * RN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(z)))  
##
##                RPNmonth[i][y] = RPN[0] * RPN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                PSWmonth[i][y] = PSW[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * PSW[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                UCPmonth[i][y] = UCP[0] * UCP[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##
##                ExecChefmonth[i][y] = ExecChef[0] * ExecChef[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Sousmonth[i][y] = Sous[0] * Sous[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Cookmonth[i][y] = Cook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Cook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                #Servermonth[i][y] = Serverhours[i][y] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(y))) 
##
##                Servermonth[i][y] = Server[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Dietaidemonth[i][y] = Dietaide[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Dietaide[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Prepcookmonth[i][y] = Prepcook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Prepcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Breakcookmonth[i][y] = Breakcook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Breakcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Maitredmonth[i][y] = Maitred[0] * Maitred[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Dishwashermonth[i][y] = Dishwasher[0] * Dishwasher[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                #Housekeepermonth[i][y] = Housekeeperhours[i][y] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(y))) 
##
##                Housekeepermonth[i][y] = Housekeeper[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Laundrymonth[i][y] = Laundry[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Laundry[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Maintmanagermonth[i][y] = Maintmanager[0] * Maintmanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Maintassistmonth[i][y] = Maintassist[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Maintassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Lifestylemanagermonth[i][y] = Lifestylemanager[0] * Lifestylemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(z))) 
##
##                Lifestyleassistmonth[i][y] = Lifestyleassist[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Lifestyleassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Rectherapistmonth[i][y] = Rectherapist[0] * Rectherapist[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Drivermonth[i][y] = Driver[0] * Driver[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Marketermonth[i][y] = Marketer[0] * Marketer[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                EDmonth[i][y] = ED[0] * ED[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Officemanagermonth[i][y] = Officemanager[0] * Officemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##                Conciergemonth[i][y] = Concierge[0] * Concierge[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+(Input['Staffinc']/11.25*(z))) 
##
##
##                Nursingmonth[i][y] = Docmonth[i][y] + RNmonth[i][y] + RPNmonth[i][y] + PSWmonth[i][y] + UCPmonth[i][y]
##
##                Foodmonth[i][y] = ExecChefmonth[i][y] + Sousmonth[i][y] + Cookmonth[i][y] + Servermonth[i][y] + Dietaidemonth[i][y] + Prepcookmonth[i][y] + Breakcookmonth[i][y] + Maitredmonth[i][y] + Dishwashermonth[i][y] 
##
##                Housekeepingmonth[i][y] = Housekeepermonth[i][y] + Laundrymonth[i][y]
##
##                Maintenancemonth[i][y] = Maintmanagermonth[i][y] + Maintassistmonth[i][y]
##
##                Lifestylemonth[i][y] = Lifestylemanagermonth[i][y] + Lifestyleassistmonth[i][y] + Rectherapistmonth[i][y] + Drivermonth[i][y]
##
##                Marketingmonth[i][y] = Marketermonth[i][y]
##
##                Adminmonth[i][y] = EDmonth[i][y] + Officemanagermonth[i][y] + Conciergemonth[i][y]

                Docmonth[i][y] = Doc[0] * Doc[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                RNmonth[i][y] = RN[0] * RN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                RPNmonth[i][y] = RPN[0] * RPN[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                PSWmonth[i][y] = PSW[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * PSW[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                UCPmonth[i][y] = UCP[0] * UCP[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                ExecChefmonth[i][y] = ExecChef[0] * ExecChef[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Sousmonth[i][y] = Sous[0] * Sous[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Cookmonth[i][y] = Cook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Cook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                #Servermonth[i][y] = Serverhours[i][y] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+((LeaseUp['Years']-2)*Input['Staffinc']))

                Servermonth[i][y] = Server[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Server[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Dietaidemonth[i][y] = Dietaide[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Dietaide[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Prepcookmonth[i][y] = Prepcook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Prepcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Breakcookmonth[i][y] = Breakcook[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Breakcook[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Maitredmonth[i][y] = Maitred[0] * Maitred[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Dishwashermonth[i][y] = Dishwasher[0] * Dishwasher[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))




                #Housekeepermonth[i][y] = Housekeeper[i][y] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) * (1 + (Input['Staffinc'] / 2))/(1+((LeaseUp['Years']-2)*Input['Staffinc']))


                Housekeepermonth[i][y] = Housekeeper[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Housekeeper[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Laundrymonth[i][y] = Laundry[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Laundry[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                Maintmanagermonth[i][y] = Maintmanager[0] * Maintmanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Maintassistmonth[i][y] = Maintassist[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Maintassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                Lifestylemanagermonth[i][y] = Lifestylemanager[0] * Lifestylemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Lifestyleassistmonth[i][y] = Lifestyleassist[0] * ResdaysMonth[i][y]/StabResDaysMonth[y] * Lifestyleassist[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Rectherapistmonth[i][y] = Rectherapist[0] * Rectherapist[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Drivermonth[i][y] = Driver[0] * Driver[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                Marketermonth[i][y] = Marketer[0] * Marketer[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))



                EDmonth[i][y] = ED[0] * ED[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Officemanagermonth[i][y] = Officemanager[0] * Officemanager[1] * ManagerBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))

                Conciergemonth[i][y] = Concierge[0] * Concierge[1] * MonthBenefits[i][y] * (DaysMonth[i][y]/14) / ((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-y))


                Nursingmonth[i][y] = Docmonth[i][y] + RNmonth[i][y] + RPNmonth[i][y] + PSWmonth[i][y] + UCPmonth[i][y]

                Foodmonth[i][y] = ExecChefmonth[i][y] + Sousmonth[i][y] + Cookmonth[i][y] + Servermonth[i][y] + Dietaidemonth[i][y] + Prepcookmonth[i][y] + Breakcookmonth[i][y] + Maitredmonth[i][y] + Dishwashermonth[i][y] 

                Housekeepingmonth[i][y] = Housekeepermonth[i][y] + Laundrymonth[i][y]

                Maintenancemonth[i][y] = Maintmanagermonth[i][y] + Maintassistmonth[i][y]

                Lifestylemonth[i][y] = Lifestylemanagermonth[i][y] + Lifestyleassistmonth[i][y] + Rectherapistmonth[i][y] + Drivermonth[i][y]

                Marketingmonth[i][y] = Marketermonth[i][y]

                Adminmonth[i][y] = EDmonth[i][y] + Officemanagermonth[i][y] + Conciergemonth[i][y]





                s = s + 1

                z = z - 1








    for i in range(LeaseUp['Years']-1):



        if i == 0:

            createconsol = wb.active

            consol = wb['consol']

            consol.title = "Consolidated"

            source = wb.active

            target = wb['yearly']

            target = wb.copy_worksheet(target)

            target.title = "Year "+str(Year)

            #Consolidated Row Titles

            consol[get_column_letter(col-3)+"1"] = Input['Facilityname']
            consol[get_column_letter(col-3)+"2"] = str(Input['Suitecount'])+" Units"
            consol[get_column_letter(col-3)+"3"] = "Lease Up to Stable Model"
            consol[get_column_letter(col-3)+"4"] = ""
            consol[get_column_letter(col-3)+"5"] = "Revenues"
            consol[get_column_letter(col-3)+"6"] = ""
            consol[get_column_letter(col-3)+"7"] = "Rent Revenue"
            consol[get_column_letter(col-3)+"8"] = "Second Occupant"
            consol[get_column_letter(col-3)+"9"] = "Respite"
            consol[get_column_letter(col-3)+"10"] = "Additional Care"
            consol[get_column_letter(col-3)+"11"] = "Other Revenue"
            consol[get_column_letter(col-3)+"12"] = ""
            consol[get_column_letter(col-3)+"13"] = "Total Revenue"
            consol[get_column_letter(col-3)+"14"] = ""
            consol[get_column_letter(col-3)+"15"] = ""
            consol[get_column_letter(col-3)+"16"] = "Expenses"
            consol[get_column_letter(col-3)+"17"] = ""
            consol[get_column_letter(col-3)+"18"] = "Salaries and Wages"
            consol[get_column_letter(col-3)+"19"] = ""
            consol[get_column_letter(col-3)+"20"] = "Additional Care"
            consol[get_column_letter(col-3)+"21"] = "Nursing"
            consol[get_column_letter(col-3)+"22"] = "Food Service"
            consol[get_column_letter(col-3)+"23"] = "Housekeeping"
            consol[get_column_letter(col-3)+"24"] = "Lifestyles"
            consol[get_column_letter(col-3)+"25"] = "Maintenance"
            consol[get_column_letter(col-3)+"26"] = "Administration"
            consol[get_column_letter(col-3)+"27"] = "Marketing"
            consol[get_column_letter(col-3)+"28"] = ""
            consol[get_column_letter(col-3)+"29"] = "Total Salaries and Wages"
            consol[get_column_letter(col-3)+"30"] = ""
            consol[get_column_letter(col-3)+"31"] = ""
            consol[get_column_letter(col-3)+"32"] = "Other Expenses"
            consol[get_column_letter(col-3)+"33"] = ""
            consol[get_column_letter(col-3)+"34"] = "Nursing"
            consol[get_column_letter(col-3)+"35"] = "Food Cost"
            consol[get_column_letter(col-3)+"36"] = "Food Other"
            consol[get_column_letter(col-3)+"37"] = "Housekeeping"
            consol[get_column_letter(col-3)+"38"] = "Lifestyles"
            consol[get_column_letter(col-3)+"39"] = "Maintenance"
            consol[get_column_letter(col-3)+"40"] = "Administration"
            consol[get_column_letter(col-3)+"41"] = "Marketing" 
            consol[get_column_letter(col-3)+"42"] = "Utilities" 
            consol[get_column_letter(col-3)+"43"] = "Property Taxes"
            consol[get_column_letter(col-3)+"44"] = ""
            consol[get_column_letter(col-3)+"45"] = "Total Other Expenses"
            consol[get_column_letter(col-3)+"46"] = ""
            consol[get_column_letter(col-3)+"47"] = "Management Fees"
            consol[get_column_letter(col-3)+"48"] = ""
            consol[get_column_letter(col-3)+"49"] = "Total Expenses"
            consol[get_column_letter(col-3)+"50"] = ""
            consol[get_column_letter(col-3)+"51"] = ""
            consol[get_column_letter(col-3)+"52"] = "Net Operating Income"

            #Year 1 row titles

            target['A1'] = Input['Facilityname']
            target['A2'] = str(Input['Suitecount'])+" Units"
            target['A3'] = str(CurrentYear) + " Lease Up Model"
            target['A4'] = ""
            target['A5'] = "Revenues"
            target['A6'] = ""
            target['A7'] = "Rent Revenue"
            target['A8'] = "Second Occupant"
            target['A9'] = "Respite"
            target['A10'] = "Additional Care"
            target['A11'] = "Other Revenue"
            target['A12'] = ""
            target['A13'] = "Total Revenue"
            target['A14'] = ""
            target['A15'] = ""
            target['A16'] = "Expenses"
            target['A17'] = ""
            target['A18'] = "Salaries and Wages"
            target['A19'] = ""
            target['A20'] = "Additional Care"
            target['A21'] = "Nursing"
            target['A22'] = "Food Service"
            target['A23'] = "Housekeeping"
            target['A24'] = "Lifestyles"
            target['A25'] = "Maintenance"
            target['A26'] = "Administration"
            target['A27'] = "Marketing"
            target['A28'] = ""
            target['A29'] = "Total Salaries and Wages"
            target['A30'] = ""
            target['A31'] = ""
            target['A32'] = "Other Expenses"
            target['A33'] = ""
            target['A34'] = "Nursing"
            target['A35'] = "Food Cost"
            target['A36'] = "Food Other"
            target['A37'] = "Housekeeping"
            target['A38'] = "Lifestyles"
            target['A39'] = "Maintenance"
            target['A40'] = "Administration"
            target['A41'] = "Marketing" 
            target['A42'] = "Utilities" 
            target['A43'] = "Property Taxes"
            target['A44'] = ""
            target['A45'] = "Total Other Expenses"
            target['A46'] = ""
            target['A47'] = "Management Fees"
            target['A48'] = ""
            target['A49'] = "Total Expenses"
            target['A50'] = ""
            target['A51'] = ""
            target['A52'] = "Net Operating Income"




            target['B7'] = Permrevenue[i]
            target['B8'] = Secrevenue[i]
            target['B9'] = Resprevenue[i]
            target['B10'] = Carerevenue[i]
            target['B11'] = Otherrevenue[i]
            target['B12'] = ""
            target['B13'] = "=SUM(B7:B11)"
            target['B14'] = ""
            target['B15'] = ""
            target['B16'] = ""
            target['B17'] = ""
            target['B18'] = ""
            target['B19'] = ""
            target['B20'] = sum(Addcare[i])
            target['B21'] = sum(Nursingmonth[i])
            target['B22'] = sum(Foodmonth[i])
            target['B23'] = sum(Housekeepingmonth[i])
            target['B24'] = sum(Lifestylemonth[i])
            target['B25'] = sum(Maintenancemonth[i])
            target['B26'] = sum(Adminmonth[i])
            target['B27'] = sum(Marketingmonth[i])
            target['B28'] = ""
            target['B29'] = "=SUM(B20:B27)"
            target['B30'] = ""
            target['B31'] = ""
            target['B32'] = ""
            target['B33'] = ""
            target['B34'] = sum(Nursingother[i])
            target['B35'] = sum(Food[i])
            target['B36'] = sum(Foodother[i])
            target['B37'] = sum(Housekeepingother[i])
            target['B38'] = sum(Lifestylesother[i])
            target['B39'] = sum(Maintenanceother[i])
            target['B40'] = sum(Adminother[i])
            target['B41'] = sum(Marketingother[i])
            target['B42'] = sum(Utilities[i])
            target['B43'] = sum(Proptax[i])
            target['B44'] = ""
            target['B45'] = "=SUM(B34:B43)"
            target['B46'] = ""
            target['B47'] = sum(Managementmonth[i])
            target['B48'] = ""
            target['B49'] = "=SUM(B29, B45, B47)"
            target['B50'] = ""
            target['B51'] = ""
            target['B52'] = "=B13-B49"

        else:



            source = wb.active

            target = wb['yearly']

            target = wb.copy_worksheet(target)

            target.title = "Year "+str(Year)


            target['A1'] = Input['Facilityname']
            target['A2'] = str(Input['Suitecount'])+" Units"
            target['A3'] = str(CurrentYear) + " Lease Up Model"
            target['A4'] = ""
            target['A5'] = "Revenues"
            target['A6'] = ""
            target['A7'] = "Rent Revenue"
            target['A8'] = "Second Occupant"
            target['A9'] = "Respite"
            target['A10'] = "Additional Care"
            target['A11'] = "Other Revenue"
            target['A12'] = ""
            target['A13'] = "Total Revenue"
            target['A14'] = ""
            target['A15'] = ""
            target['A16'] = "Expenses"
            target['A17'] = ""
            target['A18'] = "Salaries and Wages"
            target['A19'] = ""
            target['A20'] = "Additional Care"
            target['A21'] = "Nursing"
            target['A22'] = "Food Service"
            target['A23'] = "Housekeeping"
            target['A24'] = "Lifestyles"
            target['A25'] = "Maintenance"
            target['A26'] = "Administration"
            target['A27'] = "Marketing"
            target['A28'] = ""
            target['A29'] = "Total Salaries and Wages"
            target['A30'] = ""
            target['A31'] = ""
            target['A32'] = "Other Expenses"
            target['A33'] = ""
            target['A34'] = "Nursing"
            target['A35'] = "Food Cost"
            target['A36'] = "Food Other"
            target['A37'] = "Housekeeping"
            target['A38'] = "Lifestyles"
            target['A39'] = "Maintenance"
            target['A40'] = "Administration"
            target['A41'] = "Marketing" 
            target['A42'] = "Utilities" 
            target['A43'] = "Property Taxes"
            target['A44'] = ""
            target['A45'] = "Total Other Expenses"
            target['A46'] = ""
            target['A47'] = "Management Fees"
            target['A48'] = ""
            target['A49'] = "Total Expenses"
            target['A50'] = ""
            target['A51'] = ""
            target['A52'] = "Net Operating Income"

            target['B7'] = Permrevenue[i]
            target['B8'] = Secrevenue[i]
            target['B9'] = Resprevenue[i]
            target['B10'] = Carerevenue[i]
            target['B11'] = Otherrevenue[i]
            target['B12'] = ""
            target['B13'] = "=SUM(B7:B11)"
            target['B14'] = ""
            target['B15'] = ""
            target['B16'] = ""
            target['B17'] = ""
            target['B18'] = ""
            target['B19'] = ""
            target['B20'] = sum(Addcare[i])
            target['B21'] = sum(Nursingmonth[i])
            target['B22'] = sum(Foodmonth[i])
            target['B23'] = sum(Housekeepingmonth[i])
            target['B24'] = sum(Lifestylemonth[i])
            target['B25'] = sum(Maintenancemonth[i])
            target['B26'] = sum(Adminmonth[i])
            target['B27'] = sum(Marketingmonth[i])
            target['B28'] = ""
            target['B29'] = "=SUM(B20:B27)"
            target['B30'] = ""
            target['B31'] = ""
            target['B32'] = ""
            target['B33'] = ""
            target['B34'] = sum(Nursingother[i])
            target['B35'] = sum(Food[i])
            target['B36'] = sum(Foodother[i])
            target['B37'] = sum(Housekeepingother[i])
            target['B38'] = sum(Lifestylesother[i])
            target['B39'] = sum(Maintenanceother[i])
            target['B40'] = sum(Adminother[i])
            target['B41'] = sum(Marketingother[i])
            target['B42'] = sum(Utilities[i])
            target['B43'] = sum(Proptax[i])
            target['B44'] = ""
            target['B45'] = "=SUM(B34:B43)"
            target['B46'] = ""
            target['B47'] = sum(Managementmonth[i])
            target['B48'] = ""
            target['B49'] = "=SUM(B29, B45, B47)"
            target['B50'] = ""
            target['B51'] = ""
            target['B52'] = "=B13-B49"










        #Set Starting Column

        x = 0

        while x < 12:

            counter = 3


            target[Column[x]+str(counter)] = Permoccupied[i][x]
            counter += 1            
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = Month[x]+" " + str(CurrentYear+Yearadj[x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(MonthRent[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(MonthSec[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(MonthResp[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(MonthAdd[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(MonthOther[i][x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"7:"+Column[x]+"11)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(Addcare[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Nursingmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Foodmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Housekeepingmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Lifestylemonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Maintenancemonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Adminmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Marketingmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"20:"+Column[x]+"27)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(Nursingother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Food[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Foodother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Housekeepingother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Lifestylesother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Maintenanceother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Adminother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Marketingother[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Utilities[i][x])
            counter += 1
            target[Column[x]+str(counter)] = float(Proptax[i][x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"34:"+Column[x]+"43)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(Managementmonth[i][x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"29, "+Column[x]+"45, "+Column[x]+"47)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "="+Column[x]+"13-"+Column[x]+"49"


            #Add to consol

            counter = 3



            consol[get_column_letter(col)+str(counter)] = Permoccupied[i][x]
            counter += 1            
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = Month[x]+" " + str(CurrentYear+Yearadj[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(MonthRent[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(MonthSec[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] =  float(MonthResp[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(MonthAdd[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(MonthOther[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"7:"+get_column_letter(col)+"11)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Addcare[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Nursingmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Foodmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Housekeepingmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Lifestylemonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Maintenancemonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Adminmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Marketingmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"20:"+get_column_letter(col)+"27)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Nursingother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Food[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Foodother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Housekeepingother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Lifestylesother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Maintenanceother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Adminother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Marketingother[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Utilities[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Proptax[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"34:"+get_column_letter(col)+"43)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Managementmonth[i][x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"29, "+get_column_letter(col)+"45, "+get_column_letter(col)+"47)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "="+get_column_letter(col)+"13-"+get_column_letter(col)+"49"



            col = col + 1
            x = x + 1





        wb.create_sheet("Inputs "+str(Year))

        Inputs = wb['Inputs '+str(Year)]


        Inputs['A1'] = "Month"
        Inputs['A2'] = "Days in Month"
        Inputs['A3'] = ""
        Inputs['A4'] = "Perm Occupied"
        Inputs['A5'] = "Second Occupants"
        Inputs['A6'] = "Respite Occupants"
        Inputs['A7'] = ""
        Inputs['A8'] = "Resident Days"
        Inputs['A9'] = "Stable Resident Days"
        Inputs['A10'] = "Average Suite Rate"
        Inputs['A11'] = "Second Occupant Rate"
        Inputs['A12'] = "Respite Daily Rate"
        Inputs['A13'] = ""
        Inputs['A14'] = "Rental Revenue"
        Inputs['A15'] = "Second Occupant Revenue"
        Inputs['A16'] = "Respite Revenue"
        Inputs['A17'] = ""
        Inputs['A18'] = "Additional care PRD"
        Inputs['A19'] = "Other Revenue PRD"
        Inputs['A20'] = ""
        Inputs['A21'] = "Additional Care Revenue"
        Inputs['A22'] = "Other Revenue"
        Inputs['A23'] = ""
        Inputs['A24'] = "Total Revenue"
        Inputs['A25'] = ""
        Inputs['A26'] = "Additional Care Cost Percentage"
        Inputs['A27'] = "Additional Care Cost"
        Inputs['A28'] = ""
        Inputs['A29'] = "DoC Hours"
        Inputs['A30'] = "DoC Rate"
        Inputs['A31'] = "DoC Benefits"
        Inputs['A32'] = "DoC Cost"
        Inputs['A33'] = ""
        Inputs['A34'] = "RN Hours"
        Inputs['A35'] = "RN Rate"
        Inputs['A36'] = "RN Benefits"
        Inputs['A37'] = "RN Cost"
        Inputs['A38'] = ""
        Inputs['A39'] = "RPN Hours"
        Inputs['A40'] = "RPN Rate"
        Inputs['A41'] = "RPN Benefits"
        Inputs['A42'] = "RPN Cost"
        Inputs['A43'] = ""
        Inputs['A44'] = "PSW Hours"
        Inputs['A45'] = "PSW Rate"
        Inputs['A46'] = "PSW Benefits"
        Inputs['A47'] = "PSW Cost"
        Inputs['A48'] = ""
        Inputs['A49'] = "UCP Hours"
        Inputs['A50'] = "UCP Rate"
        Inputs['A51'] = "UCP Benefits"
        Inputs['A52'] = "UCP Cost"
        Inputs['A53'] = ""
        Inputs['A54'] = "Nursing Salaries"
        Inputs['A55'] = ""     
        Inputs['A56'] = "Exec Chef Hours"
        Inputs['A57'] = "Exec Chef Rate"
        Inputs['A58'] = "Exec Chef Benefits"
        Inputs['A59'] = "Exec Chef Cost"
        Inputs['A60'] = ""
        Inputs['A61'] = "Sous Chef Hours"
        Inputs['A62'] = "Sous Chef Rate"
        Inputs['A63'] = "Sous Chef Benefits"
        Inputs['A64'] = "Sous Chef Cost"
        Inputs['A65'] = ""
        Inputs['A66'] = "Cook Hours"
        Inputs['A67'] = "Cook Rate"
        Inputs['A68'] = "Cook Benefits"
        Inputs['A69'] = "Cook Cost"
        Inputs['A70'] = ""
        Inputs['A71'] = "Server Hours"
        Inputs['A72'] = "Server Rate"
        Inputs['A73'] = "Server Benefits"
        Inputs['A74'] = "Server Cost"
        Inputs['A75'] = ""
        Inputs['A76'] = "DietAide Hours"
        Inputs['A77'] = "DietAide Rate"
        Inputs['A78'] = "DietAide Benefits"
        Inputs['A79'] = "DietAide Cost"
        Inputs['A80'] = ""
        Inputs['A81'] = "Prep Cook Hours"
        Inputs['A82'] = "Prep Cook Rate"
        Inputs['A83'] = "Prep Cook Benefits"
        Inputs['A84'] = "Prep Cook Cost"
        Inputs['A85'] = ""
        Inputs['A86'] = "Breakfast Cook Hours"
        Inputs['A87'] = "Breakfast Cook Rate"
        Inputs['A88'] = "Breakfast Cook Benefits"
        Inputs['A89'] = "Breakfast Cook Cost"
        Inputs['A90'] = ""
        Inputs['A91'] = "Maitre'D Hours"
        Inputs['A92'] = "Maitre'D Rate"
        Inputs['A93'] = "Maitre'D Benefits"
        Inputs['A94'] = "Maitre'D Cost"
        Inputs['A95'] = ""
        Inputs['A96'] = "Dishwasher Hours"
        Inputs['A97'] = "Dishwasher Rate"
        Inputs['A98'] = "Dishwasher Benefits"
        Inputs['A99'] = "Dishwasher Cost"
        Inputs['A100'] = ""
        Inputs['A101'] = "Food Salaries"
        Inputs['A102'] = ""
        Inputs['A103'] = "Housekeeper Hours"
        Inputs['A104'] = "Housekeeper Rate"
        Inputs['A105'] = "Housekeeper Benefits"
        Inputs['A106'] = "Housekeeper Cost"
        Inputs['A107'] = ""
        Inputs['A108'] = "Laundry Hours"
        Inputs['A109'] = "Laundry Rate"
        Inputs['A110'] = "Laundry Benefits"
        Inputs['A111'] = "Laundry Cost"
        Inputs['A112'] = ""
        Inputs['A113'] = "Housekeeping Salaries"    
        Inputs['A114'] = ""
        Inputs['A115'] = "Maintenance Manager Hours"
        Inputs['A116'] = "Maintenance Manager Rate"
        Inputs['A117'] = "Maintenance Manager Benefits"
        Inputs['A118'] = "Maintenance Manager Cost"
        Inputs['A119'] = ""
        Inputs['A120'] = "Maintenance Assistant Hours"
        Inputs['A121'] = "Maintenance Assistant Rate"
        Inputs['A122'] = "Maintenance Assistant Benefits"
        Inputs['A123'] = "Maintenance Assistant Cost"
        Inputs['A124'] = ""
        Inputs['A125'] = "Maintenance Salaries"
        Inputs['A126'] = ""
        Inputs['A127'] = "Lifestyle Manager Hours"
        Inputs['A128'] = "Lifestyle Manager Rate"
        Inputs['A129'] = "Lifestyle Manager Benefits"
        Inputs['A130'] = "Lifestyle Manager Cost"
        Inputs['A131'] = ""
        Inputs['A132'] = "Lifestyle Assistant Hours"
        Inputs['A133'] = "Lifestyle Assistant Rate"
        Inputs['A134'] = "Lifestyle Assistant Benefits"
        Inputs['A135'] = "Lifestyle Assistant Cost"
        Inputs['A136'] = ""
        Inputs['A137'] = "Rec Therapist Hours"
        Inputs['A138'] = "Rec Therapist Rate"
        Inputs['A139'] = "Rec Therapist Benefits"
        Inputs['A140'] = "Rec Therapist Cost"
        Inputs['A141'] = ""
        Inputs['A142'] = "Driver Hours"
        Inputs['A143'] = "Driver Rate"
        Inputs['A144'] = "Driver Benefits"
        Inputs['A145'] = "Driver Cost"
        Inputs['A146'] = ""
        Inputs['A147'] = "Lifestyles Salaries"
        Inputs['A148'] = ""
        Inputs['A149'] = "Marketer Hours"
        Inputs['A150'] = "Marketer Rate"
        Inputs['A151'] = "Marketer Benefits"
        Inputs['A152'] = "Marketer Cost"
        Inputs['A153'] = ""
        Inputs['A154'] = "Marketing Salaries"
        Inputs['A155'] = ""
        Inputs['A156'] = "ED Hours"
        Inputs['A157'] = "ED Rate"
        Inputs['A158'] = "ED Benefits"
        Inputs['A159'] = "ED Cost"
        Inputs['A160'] = ""
        Inputs['A161'] = "Office Manager Hours"
        Inputs['A162'] = "Office Manager Rate"
        Inputs['A163'] = "Office Manager Benefits"
        Inputs['A164'] = "Office Manager Cost"
        Inputs['A165'] = ""
        Inputs['A166'] = "Concierge Hours"
        Inputs['A167'] = "Concierge Rate"
        Inputs['A168'] = "Concierge Benefits"
        Inputs['A169'] = "Concierge Cost"
        Inputs['A170'] = ""
        Inputs['A171'] = "Administration Salaries"
        Inputs['A172'] = ""
        Inputs['A173'] = "Total Salaries and Wages"
        Inputs['A174'] = ""
        Inputs['A175'] = "Nursing Other PRD"
        Inputs['A176'] = "Nursing Other Expenses"
        Inputs['A177'] = ""
        Inputs['A178'] = "Food Cost PRD"
        Inputs['A179'] = "Food Cost"
        Inputs['A180'] = ""
        Inputs['A181'] = "Food - Other PRD"
        Inputs['A182'] = "Food - Other Cost"
        Inputs['A183'] = ""
        Inputs['A184'] = "Housekeeping Other PRD"
        Inputs['A185'] = "Housekeeping Cost"
        Inputs['A186'] = ""
        Inputs['A187'] = "Lifestyle Other PRD"
        Inputs['A188'] = "Lifestyle Cost"
        Inputs['A189'] = ""
        Inputs['A190'] = "Maintenance Other PRD"
        Inputs['A191'] = "Maintenance Cost"
        Inputs['A192'] = ""
        Inputs['A193'] = "Admin Other PRD"
        Inputs['A194'] = "Admin Cost"
        Inputs['A195'] = ""
        Inputs['A196'] = "Marketing Other PRD"
        Inputs['A197'] = "Marketing Cost"
        Inputs['A198'] = ""
        Inputs['A199'] = "Utilities PRD"
        Inputs['A200'] = "Utilities Cost"
        Inputs['A201'] = ""
        Inputs['A202'] = "Property Tax PRD"
        Inputs['A203'] = "Property Tax Cost"
        Inputs['A204'] = ""
        Inputs['A205'] = "Total Other Expenses"
        Inputs['A206'] = ""
        Inputs['A207'] = "Management Fee Percentage"
        Inputs['A208'] = "Management Fee"
        Inputs['A209'] = ""
        Inputs['A210'] = "Net Operating Income"





        #if i == 0 and (LeaseUp['Years']-2) > 0:

        if i == 0:

            x = 0

            while x < 12:

                counter = 1


                Inputs[Column[x]+str(counter)] = Month[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = DaysMonth[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Permoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Secoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Respoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "=("+str(Column[x])+"2*"+str(Column[x])+"4)+("+str(Column[x])+"2*"+str(Column[x])+"5)+("+str(Column[x])+"2*"+str(Column[x])+"6)"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = AvgRate[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['SecRate']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['RespRate']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"4*"+str(Column[x])+"10"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"5*"+str(Column[x])+"11"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"6*"+str(Column[x])+"2*"+str(Column[x])+"12"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Addcare']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Otherincome']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"18"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"19"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"14+"+str(Column[x])+"15+"+str(Column[x])+"16+"+str(Column[x])+"21+"+str(Column[x])+"22"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['Addcarecost']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"21*"+str(Column[x])+"26"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Doc[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Doc[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"29*"+str(Column[x])+"30*"+str(Column[x])+"31"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RN[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RN[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"34*"+str(Column[x])+"35*"+str(Column[x])+"36"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RPN[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RPN[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"39*"+str(Column[x])+"40*"+str(Column[x])+"41"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PSW[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PSW[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"44*"+str(Column[x])+"45*"+str(Column[x])+"46"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = UCP[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = UCP[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"49*"+str(Column[x])+"50*"+str(Column[x])+"51"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"32+"+str(Column[x])+"37+"+str(Column[x])+"42+"+str(Column[x])+"47+"+str(Column[x])+"52"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ExecChef[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ExecChef[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"56*"+str(Column[x])+"57*"+str(Column[x])+"58"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Sous[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Sous[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"61*"+str(Column[x])+"62*"+str(Column[x])+"63"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Cook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Cook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"66*"+str(Column[x])+"67*"+str(Column[x])+"68"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Server[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Server[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"71*"+str(Column[x])+"72*"+str(Column[x])+"73"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dietaide[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dietaide[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"76*"+str(Column[x])+"77*"+str(Column[x])+"78"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Prepcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Prepcook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"81*"+str(Column[x])+"82*"+str(Column[x])+"83"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Breakcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Breakcook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"86*"+str(Column[x])+"87*"+str(Column[x])+"88"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maitred[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maitred[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"91*"+str(Column[x])+"92*"+str(Column[x])+"93"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dishwasher[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dishwasher[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"96*"+str(Column[x])+"97*"+str(Column[x])+"98"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"59+"+str(Column[x])+"64+"+str(Column[x])+"69+"+str(Column[x])+"74+"+str(Column[x])+"79+"+str(Column[x])+"84+"+str(Column[x])+"89+"+str(Column[x])+"94+"+str(Column[x])+"99"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Housekeeper[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Housekeeper[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"103*"+str(Column[x])+"104*"+str(Column[x])+"105"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Laundry[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Laundry[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"108*"+str(Column[x])+"109*"+str(Column[x])+"110"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"106+"+str(Column[x])+"111"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintmanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintmanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"115*"+str(Column[x])+"116*"+str(Column[x])+"117"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintassist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"120*"+str(Column[x])+"121*"+str(Column[x])+"122"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"118+"+str(Column[x])+"123"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestylemanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestylemanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"127*"+str(Column[x])+"128*"+str(Column[x])+"129"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestyleassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestyleassist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"132*"+str(Column[x])+"133*"+str(Column[x])+"134"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Rectherapist[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Rectherapist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"137*"+str(Column[x])+"138*"+str(Column[x])+"139"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Driver[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Driver[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"142*"+str(Column[x])+"143*"+str(Column[x])+"144"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"130+"+str(Column[x])+"135+"+str(Column[x])+"140+"+str(Column[x])+"145"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Marketer[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Marketer[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"149*"+str(Column[x])+"150*"+str(Column[x])+"151"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"152"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ED[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ED[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"156*"+str(Column[x])+"157*"+str(Column[x])+"158"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Officemanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Officemanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"161*"+str(Column[x])+"162*"+str(Column[x])+"163"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Concierge[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Concierge[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"166*"+str(Column[x])+"167*"+str(Column[x])+"168"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"159+"+str(Column[x])+"164+"+str(Column[x])+"169"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"54+"+str(Column[x])+"101+"+str(Column[x])+"113+"+str(Column[x])+"125+"+str(Column[x])+"147+"+str(Column[x])+"154+"+str(Column[x])+"171+"+str(Column[x])+"27"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Nursing'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"175"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Foodcost'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"178"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Foodother'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"181"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Housekeeping'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"184"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Lifestyles'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"187"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Maintenance'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"190"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Admin'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"193"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Marketing'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) * 2
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"196"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Utility'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) *.85
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"199"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Proptax'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"202"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"176+"+str(Column[x])+"179+"+str(Column[x])+"182+"+str(Column[x])+"185+"+str(Column[x])+"188+"+str(Column[x])+"191+"+str(Column[x])+"194+"+str(Column[x])+"197+"+str(Column[x])+"200+"+str(Column[x])+"203"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['Mgmt']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "=IF("+str(Column[x])+"24*"+str(Column[x])+"207>"+str(Input['MinMgmt'])+", "+str(Column[x])+"24*"+str(Column[x])+"207, "+str(Input['MinMgmt'])+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24-"+str(Column[x])+"205-"+str(Column[x])+"208-"+str(Column[x])+"173"


                x = x + 1



##        elif i == 0:
##
##            x = 0
##            
##            while x < 12:
##
##                counter = 1
##
##
##                Inputs[Column[x]+str(counter)] = Month[x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = DaysMonth[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Permoccupied[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Secoccupied[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Respoccupied[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "=("+str(Column[x])+"2*"+str(Column[x])+"4)+("+str(Column[x])+"2*"+str(Column[x])+"5)+("+str(Column[x])+"2*"+str(Column[x])+"6)"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = StabResDaysMonth[x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = AvgRate[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Input['SecRate']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Input['RespRate']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"4*"+str(Column[x])+"10"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"5*"+str(Column[x])+"11"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"6*"+str(Column[x])+"2*"+str(Column[x])+"12"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Addcare']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Otherincome']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"18"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"19"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"14+"+str(Column[x])+"15+"+str(Column[x])+"16+"+str(Column[x])+"21+"+str(Column[x])+"22"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Input['Addcarecost']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"21*"+str(Column[x])+"26"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Doc[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Doc[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"29*"+str(Column[x])+"30*"+str(Column[x])+"31"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = RN[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = RN[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"34*"+str(Column[x])+"35*"+str(Column[x])+"36"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = RPN[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = RPN[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"39*"+str(Column[x])+"40*"+str(Column[x])+"41"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PSW[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PSW[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"44*"+str(Column[x])+"45*"+str(Column[x])+"46"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = UCP[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = UCP[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"49*"+str(Column[x])+"50*"+str(Column[x])+"51"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"32+"+str(Column[x])+"37+"+str(Column[x])+"42+"+str(Column[x])+"47+"+str(Column[x])+"52"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ExecChef[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ExecChef[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"56*"+str(Column[x])+"57*"+str(Column[x])+"58"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Sous[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Sous[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"61*"+str(Column[x])+"62*"+str(Column[x])+"63"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Cook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Cook[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"66*"+str(Column[x])+"67*"+str(Column[x])+"68"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Server[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Server[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"71*"+str(Column[x])+"72*"+str(Column[x])+"73"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Dietaide[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Dietaide[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"76*"+str(Column[x])+"77*"+str(Column[x])+"78"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Prepcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Prepcook[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"81*"+str(Column[x])+"82*"+str(Column[x])+"83"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Breakcook[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Breakcook[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"86*"+str(Column[x])+"87*"+str(Column[x])+"88"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maitred[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maitred[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"91*"+str(Column[x])+"92*"+str(Column[x])+"93"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Dishwasher[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Dishwasher[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"96*"+str(Column[x])+"97*"+str(Column[x])+"98"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"59+"+str(Column[x])+"64+"+str(Column[x])+"69+"+str(Column[x])+"74+"+str(Column[x])+"79+"+str(Column[x])+"84+"+str(Column[x])+"89+"+str(Column[x])+"94+"+str(Column[x])+"99"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Housekeeper[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Housekeeper[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"103*"+str(Column[x])+"104*"+str(Column[x])+"105"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Laundry[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Laundry[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"108*"+str(Column[x])+"109*"+str(Column[x])+"110"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"106+"+str(Column[x])+"111"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maintmanager[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maintmanager[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"115*"+str(Column[x])+"116*"+str(Column[x])+"117"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maintassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Maintassist[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"120*"+str(Column[x])+"121*"+str(Column[x])+"122"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"118+"+str(Column[x])+"123"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Lifestylemanager[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Lifestylemanager[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"127*"+str(Column[x])+"128*"+str(Column[x])+"129"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Lifestyleassist[0] * ResdaysMonth[i][11]/StabResDaysMonth[11]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Lifestyleassist[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"132*"+str(Column[x])+"133*"+str(Column[x])+"134"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Rectherapist[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Rectherapist[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"137*"+str(Column[x])+"138*"+str(Column[x])+"139"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Driver[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Driver[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"142*"+str(Column[x])+"143*"+str(Column[x])+"144"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"130+"+str(Column[x])+"135+"+str(Column[x])+"140+"+str(Column[x])+"145"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Marketer[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Marketer[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"149*"+str(Column[x])+"150*"+str(Column[x])+"151"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"152"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ED[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ED[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"156*"+str(Column[x])+"157*"+str(Column[x])+"158"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Officemanager[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Officemanager[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x)))  
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"161*"+str(Column[x])+"162*"+str(Column[x])+"163"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Concierge[0]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Concierge[1]*(1 + (Input['Staffinc'] / 2)) /(1+(Input['Staffinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"166*"+str(Column[x])+"167*"+str(Column[x])+"168"+"*("+str(DaysMonth[i][x]/14)+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"159+"+str(Column[x])+"164+"+str(Column[x])+"169"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"54+"+str(Column[x])+"101+"+str(Column[x])+"113+"+str(Column[x])+"125+"+str(Column[x])+"147+"+str(Column[x])+"154+"+str(Column[x])+"171+"+str(Column[x])+"27"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Nursing'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"175"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Foodcost'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"178"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Foodother'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"181"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Housekeeping'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"184"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Lifestyles'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"187"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Maintenance'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"190"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Admin'] / (1+(Input['Otherinc']/11.25*(x))) 
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"193"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Marketing'] / (1+(Input['Otherinc']/11.25*(x))) *2
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"196"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Utility'] / (1+(Input['Otherinc']/11.25*(x))) *.85
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"199"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = PRD['Proptax'] / (1+(Input['Otherinc']/11.25*(x)))
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"202"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"176+"+str(Column[x])+"179+"+str(Column[x])+"182+"+str(Column[x])+"185+"+str(Column[x])+"188+"+str(Column[x])+"191+"+str(Column[x])+"194+"+str(Column[x])+"197+"+str(Column[x])+"200+"+str(Column[x])+"203"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = Input['Mgmt']
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "=IF("+str(Column[x])+"24*"+str(Column[x])+"207>"+str(Input['MinMgmt'])+", "+str(Column[x])+"24*"+str(Column[x])+"207, "+str(Input['MinMgmt'])+")"
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = ""
##                counter = counter + 1
##                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24-"+str(Column[x])+"205-"+str(Column[x])+"208-"+str(Column[x])+"173"
##
##
##                x = x + 1




        #All lease up years after year 1

        else:

            z = 11
            x = 0

            while x < 12:

                counter = 1

                Inputs[Column[x]+str(counter)] = Month[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = DaysMonth[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Permoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Secoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Respoccupied[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "=("+str(Column[x])+"2*"+str(Column[x])+"4)+("+str(Column[x])+"2*"+str(Column[x])+"5)+("+str(Column[x])+"2*"+str(Column[x])+"6)"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = AvgRate[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['SecRate']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['RespRate']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"4*"+str(Column[x])+"10"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"5*"+str(Column[x])+"11"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"6*"+str(Column[x])+"2*"+str(Column[x])+"12"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Addcare']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Otherincome']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"18"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"19"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"14+"+str(Column[x])+"15+"+str(Column[x])+"16+"+str(Column[x])+"21+"+str(Column[x])+"22"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['Addcarecost']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"21*"+str(Column[x])+"26"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Doc[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Doc[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"29*"+str(Column[x])+"30*"+str(Column[x])+"31"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RN[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RN[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"34*"+str(Column[x])+"35*"+str(Column[x])+"36"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RPN[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = RPN[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"39*"+str(Column[x])+"40*"+str(Column[x])+"41"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PSW[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PSW[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"44*"+str(Column[x])+"45*"+str(Column[x])+"46"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = UCP[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = UCP[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"49*"+str(Column[x])+"50*"+str(Column[x])+"51"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"32+"+str(Column[x])+"37+"+str(Column[x])+"42+"+str(Column[x])+"47+"+str(Column[x])+"52"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ExecChef[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ExecChef[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))  
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"56*"+str(Column[x])+"57*"+str(Column[x])+"58"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Sous[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Sous[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"61*"+str(Column[x])+"62*"+str(Column[x])+"63"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Cook[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Cook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"66*"+str(Column[x])+"67*"+str(Column[x])+"68"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Server[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Server[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"71*"+str(Column[x])+"72*"+str(Column[x])+"73"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dietaide[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dietaide[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"76*"+str(Column[x])+"77*"+str(Column[x])+"78"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Prepcook[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Prepcook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"81*"+str(Column[x])+"82*"+str(Column[x])+"83"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Breakcook[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Breakcook[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))  
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"86*"+str(Column[x])+"87*"+str(Column[x])+"88"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maitred[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maitred[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"91*"+str(Column[x])+"92*"+str(Column[x])+"93"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dishwasher[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Dishwasher[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"96*"+str(Column[x])+"97*"+str(Column[x])+"98"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"59+"+str(Column[x])+"64+"+str(Column[x])+"69+"+str(Column[x])+"74+"+str(Column[x])+"79+"+str(Column[x])+"84+"+str(Column[x])+"89+"+str(Column[x])+"94+"+str(Column[x])+"99"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Housekeeper[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Housekeeper[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"103*"+str(Column[x])+"104*"+str(Column[x])+"105"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Laundry[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Laundry[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"108*"+str(Column[x])+"109*"+str(Column[x])+"110"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"106+"+str(Column[x])+"111"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintmanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintmanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))  
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"115*"+str(Column[x])+"116*"+str(Column[x])+"117"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintassist[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Maintassist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"120*"+str(Column[x])+"121*"+str(Column[x])+"122"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"118+"+str(Column[x])+"123"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestylemanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestylemanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"127*"+str(Column[x])+"128*"+str(Column[x])+"129"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestyleassist[0] * ResdaysMonth[i][x]/StabResDaysMonth[x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Lifestyleassist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"132*"+str(Column[x])+"133*"+str(Column[x])+"134"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Rectherapist[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Rectherapist[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))  
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"137*"+str(Column[x])+"138*"+str(Column[x])+"139"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Driver[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Driver[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"142*"+str(Column[x])+"143*"+str(Column[x])+"144"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"130+"+str(Column[x])+"135+"+str(Column[x])+"140+"+str(Column[x])+"145"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Marketer[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Marketer[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"149*"+str(Column[x])+"150*"+str(Column[x])+"151"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"152"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ED[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ED[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"156*"+str(Column[x])+"157*"+str(Column[x])+"158"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Officemanager[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Officemanager[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) 
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ManagerBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"161*"+str(Column[x])+"162*"+str(Column[x])+"163"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Concierge[0]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Concierge[1]/((1+(((1+Input['Staffinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = MonthBenefits[i][x]
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"166*"+str(Column[x])+"167*"+str(Column[x])+"168"+"*("+str(DaysMonth[i][x]/14)+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"159+"+str(Column[x])+"164+"+str(Column[x])+"169"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"54+"+str(Column[x])+"101+"+str(Column[x])+"113+"+str(Column[x])+"125+"+str(Column[x])+"147+"+str(Column[x])+"154+"+str(Column[x])+"171+"+str(Column[x])+"27"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Nursing'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"175"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Foodcost'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"178"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Foodother'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"181"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Housekeeping'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"184"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Lifestyles'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"187"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Maintenance'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"190"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Admin'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"193"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Marketing'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x)) *2
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"196"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Utility'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"199"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = PRD['Proptax'] / ((1+(((1+Input['Otherinc'])**(1/12))-1))**(((LeaseUp['Years']-i-2)*12)+12-x))
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"9*"+str(Column[x])+"202"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"176+"+str(Column[x])+"179+"+str(Column[x])+"182+"+str(Column[x])+"185+"+str(Column[x])+"188+"+str(Column[x])+"191+"+str(Column[x])+"194+"+str(Column[x])+"197+"+str(Column[x])+"200+"+str(Column[x])+"203"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = Input['Mgmt']
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "=IF("+str(Column[x])+"24*"+str(Column[x])+"207>"+str(Input['MinMgmt'])+", "+str(Column[x])+"24*"+str(Column[x])+"207, "+str(Input['MinMgmt'])+")"
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = ""
                counter = counter + 1
                Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24-"+str(Column[x])+"205-"+str(Column[x])+"208-"+str(Column[x])+"173"


                x = x + 1

                z = z - 1

        CurrentYear = CurrentYear + 1

        Year = Year + 1                 




def aftercalc():

    #Pulling in global variables... might not be necessary but I'm afraid to remove them quite frankly

    global wb
    global col
    global consol



    adcare = PRD['Addcare']
    otherinc = PRD['Otherincome']
    nursing = PRD['Nursing']
    foodcost = PRD['Foodcost']
    foodother = PRD['Foodother']
    housekeeping = PRD['Housekeeping']
    lifestyles = PRD['Lifestyles']
    maintenance = PRD['Maintenance']
    admin = PRD['Admin']
    marketing = PRD['Marketing']
    utility = PRD['Utility']
    proptax = PRD['Proptax']

    adoc = Doc[1]
    arn = RN[1]
    arpn = RPN[1]
    apsw = PSW[1]
    aucp = UCP[1]
    aexecchef = ExecChef[1]
    asous = Sous[1]
    acook = Cook[1]
    aserver = Server[1]
    adietaide = Dietaide[1]
    aprepcook = Prepcook[1]
    abreakcook = Breakcook[1]
    amaitred = Maitred[1]
    adishwasher = Dishwasher[1]
    ahousekeeper = Housekeeper[1]
    alaundry = Laundry[1]
    amaintmanager = Maintmanager[1]
    amaintassist = Maintassist[1]
    alifestylemanager = Lifestylemanager[1]
    alifestyleassist = Lifestyleassist[1]
    arectherapist = Rectherapist[1]
    adriver = Driver[1]
    aed = ED[1]
    aofficemanager = Officemanager[1]
    aconcierge = Concierge[1]


    arate = Input['Rate']
    aalrate = Input['ALRate']
    asecrate = Input['SecRate']
    aresprate = Input['RespRate']

    CurrentYear2 = Input['Year']


    CurrentYear = Input['Year'] + 1

    Year = LeaseUp['Years'] + 1

    ya = LeaseUp['YearsAfter']

    while ya > 0:


        #Set Initial Variables


        Input['Benefits'] = float(Input['Vac'])+float(Input['Sick'])+float(Input['CPP'])+float(Input['EI'])+float(Input['EHT'])+float(Input['WSIB'])+float(Input['Health'])+float(Input['Dental'])+float(Input['Life'])+float(Input['StaffMeals'])+float(Input['LTD'])+float(Input['Uniform'])+float(Input['HSA'])      




        adcare = round(adcare * (1+Input['Otherinc']), 5)
        otherinc = round(otherinc * (1+Input['Otherinc']), 5)
        nursing = round(nursing * (1+Input['Otherinc']), 5)
        foodcost = round(foodcost * (1+Input['Otherinc']), 5)
        foodother = round(foodother * (1+Input['Otherinc']), 5)
        housekeeping = round(housekeeping * (1+Input['Otherinc']), 5)
        lifestyles = round(lifestyles * (1+Input['Otherinc']), 5)
        maintenance = round(maintenance * (1+Input['Otherinc']), 5)
        admin = round(admin * (1+Input['Otherinc']), 5)
        marketing = round(marketing * (1+Input['Otherinc']), 5)
        utility = round(utility * (1+Input['Otherinc']), 5)
        proptax = round(proptax * (1+Input['Otherinc']), 5)


        adoc = round(adoc * (1+Input['Staffinc']), 5)
        arn = round(arn * (1+Input['Staffinc']), 5) 
        arpn = round(arpn * (1+Input['Staffinc']), 5)
        apsw = round(apsw * (1+Input['Staffinc']), 5)
        aucp = round(aucp * (1+Input['Staffinc']), 5)
        aexecchef = round(aexecchef * (1+Input['Staffinc']), 5)
        asous = round(asous * (1+Input['Staffinc']), 5)
        acook = round(acook * (1+Input['Staffinc']), 5)
        aserver = round(aserver * (1+Input['Staffinc']), 5) 
        adietaide = round(adietaide * (1+Input['Staffinc']), 5) 
        aprepcook = round(aprepcook * (1+Input['Staffinc']), 5)
        abreakcook = round(abreakcook * (1+Input['Staffinc']), 5)
        amaitred = round(amaitred * (1+Input['Staffinc']), 5)
        adishwasher = round(adishwasher * (1+Input['Staffinc']), 5)
        ahousekeeper = round(ahousekeeper * (1+Input['Staffinc']), 5) 
        alaundry = round(alaundry * (1+Input['Staffinc']), 5)
        amaintmanager = round(amaintmanager * (1+Input['Staffinc']), 5)
        amaintassist = round(amaintassist * (1+Input['Staffinc']), 5)
        alifestylemanager = round(alifestylemanager * (1+Input['Staffinc']), 5)              
        alifestyleassist = round(alifestyleassist * (1+Input['Staffinc']), 5)
        arectherapist = round(arectherapist * (1+Input['Staffinc']), 5)              
        adriver = round(adriver * (1+Input['Staffinc']), 5)
        Marketer[1] = round(Marketer[1] * (1+Input['Staffinc']), 5)
        aed = round(aed * (1+Input['Staffinc']), 5)
        aofficemanager = round(aofficemanager * (1+Input['Staffinc']), 5) 
        aconcierge = round(aconcierge * (1+Input['Staffinc']), 5)

        arate = round(arate * (1+Input['Rentinc']), 5)
        aalrate = round(aalrate * (1+Input['Rentinc']), 5)
        asecrate = round(asecrate * (1+Input['Rentinc']), 5)
        aresprate = round(aresprate * (1+Input['Rentinc']), 5) 
 
        CurrentYear2 = CurrentYear2 + 1


        AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        ResdaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        DaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthSec = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Resdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 


        Permoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Secoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Respoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabResdays = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthAdd = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthOther = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]



        StabResDaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabPermoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabSecoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StabRespoccupied = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        Addcare = {}
        Nursingother = {}
        Food = {}
        Foodother = {}
        Housekeepingother = {}
        Lifestylesother = {}
        Maintenanceother = {}
        Adminother = {}
        Marketingother = {}
        Utilities = {}
        Proptax = {}
        Managementfee = {}
        Totalother = {}



        Addcare[ya] = [0]*12
        Nursingother[ya] = [0]*12
        Food[ya] = [0]*12
        Foodother[ya] = [0]*12
        Housekeepingother[ya] = [0]*12
        Lifestylesother[ya] = [0]*12
        Maintenanceother[ya] = [0]*12
        Adminother[ya] = [0]*12
        Marketingother[ya] = [0]*12
        Utilities[ya] = [0]*12
        Proptax[ya] = [0]*12
        Managementfee[ya] = [0]*12
        Totalother[ya] = [0]*12



        Permrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Secrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Resprevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Carerevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Otherrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        Totalrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        StatPercent = Input['Stat']

        Docmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

        RNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        RPNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        PSWmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        UCPmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        ExecChefmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Sousmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Cookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Servermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dietaidemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Prepcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Breakcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maitredmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dishwashermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Laundrymonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintmanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestyleassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Rectherapistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Drivermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        EDmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Officemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Conciergemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        Nursingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Foodmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintenancemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Adminmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Managementmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        ManagerBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        PSWhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Cookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Serverhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dietaidehours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Prepcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Breakcookhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeeperhours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestyleassisthours = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]




        AvgRate = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        MonthRent = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Secrevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Carerevenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Otherrevnenue = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        ResdaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        DaysMonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        DaysYear = 0

        z = 0




        #Revenue Calculations

        Permoccupied = Input['Suitecount']*Input['Permocc']

        Secoccupied = Permoccupied*Input['Secocc']

        Respoccupied = Input['Respocc']

        Leapyearstab = CurrentYear2

        if Input['Startmonth'] == 'Jan' or 'Feb':

            Leapyearstab = Leapyearstab

        else:

            Leapyearstab = Leapyearstab + 1



        if Leapyearstab % 4 == 0:

            DaysYear = 366

            Resdays = (Permoccupied + Secoccupied + Respoccupied) * 366

            ResdaysMonth[MonthNo[0]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[1]] = (Permoccupied + Secoccupied + Respoccupied) * 29

            ResdaysMonth[MonthNo[2]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[3]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[4]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[5]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[6]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[7]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[8]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[9]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[10]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[11]] = (Permoccupied + Secoccupied + Respoccupied) * 31


            DaysMonth[MonthNo[0]] = 31

            DaysMonth[MonthNo[1]] = 29

            DaysMonth[MonthNo[2]] = 31

            DaysMonth[MonthNo[3]] = 30

            DaysMonth[MonthNo[4]] = 31

            DaysMonth[MonthNo[5]] = 30

            DaysMonth[MonthNo[6]] = 31

            DaysMonth[MonthNo[7]] = 31

            DaysMonth[MonthNo[8]] = 30

            DaysMonth[MonthNo[9]] = 31

            DaysMonth[MonthNo[10]] = 30

            DaysMonth[MonthNo[11]] = 31

        else:

            DaysYear = 365

            Resdays = (Permoccupied + Secoccupied + Respoccupied) * 365

            ResdaysMonth[MonthNo[0]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[1]] = (Permoccupied + Secoccupied + Respoccupied) * 28

            ResdaysMonth[MonthNo[2]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[3]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[4]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[5]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[6]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[7]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[8]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[9]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            ResdaysMonth[MonthNo[10]] = (Permoccupied + Secoccupied + Respoccupied) * 30

            ResdaysMonth[MonthNo[11]] = (Permoccupied + Secoccupied + Respoccupied) * 31

            DaysMonth[MonthNo[0]] = 31

            DaysMonth[MonthNo[1]] = 28

            DaysMonth[MonthNo[2]] = 31

            DaysMonth[MonthNo[3]] = 30

            DaysMonth[MonthNo[4]] = 31

            DaysMonth[MonthNo[5]] = 30

            DaysMonth[MonthNo[6]] = 31

            DaysMonth[MonthNo[7]] = 31

            DaysMonth[MonthNo[8]] = 30

            DaysMonth[MonthNo[9]] = 31

            DaysMonth[MonthNo[10]] = 30

            DaysMonth[MonthNo[11]] = 31




        while z < 12:

            #Updated Nov 19 2018

            if z == 0:

                #AvgRate[z] = arate*(1+(((1+Input['Rentinc'])**(1/12))-1))
                AvgRate[z] = arate

            else:

                AvgRate[z] = AvgRate[z-1]*((1+(((1+Input['Rentinc'])**(1/12))-1)))            



            #AvgRate[z] = arate*(1+(((1+Input['Rentinc'])**(1/12))-1)*(z))
            MonthRent[z] = AvgRate[z]*Permoccupied
            Secrevenue[z] = Secoccupied * asecrate
            Resprevenue[z] = DaysMonth[z] * aresprate * Input['Respocc']
            Carerevenue[z] = ResdaysMonth[z] * adcare
            Otherrevenue[z] = ResdaysMonth[z] * otherinc       


            z = z + 1

        Permrevenue = sum(MonthRent)

        TotSecrevenue = sum(Secrevenue)

        TotResprevenue = sum(Resprevenue)

        TotCarerevenue = sum(Carerevenue)

        TotOtherrevenue = sum(Otherrevenue)






        Totalrevenue = Permrevenue + TotSecrevenue + TotResprevenue + TotCarerevenue + TotOtherrevenue


        #Other Expense Calculations




        z = 0


        while z < 12:



            Addcare[ya][z] = Input['Addcarecost'] * Carerevenue[z]

            Nursingother[ya][z] = PRD['Nursing'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Food[ya][z] = PRD['Foodcost'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Foodother[ya][z] = PRD['Foodother'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Housekeepingother[ya][z] = PRD['Housekeeping'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Lifestylesother[ya][z] = PRD['Lifestyles'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Maintenanceother[ya][z] = PRD['Maintenance'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Adminother[ya][z] = PRD['Admin'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Marketingother[ya][z] = PRD['Marketing'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Utilities[ya][z] = PRD['Utility'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            Proptax[ya][z] = PRD['Proptax'] * Resdays * ((1+(((1+Input['Otherinc'])**(1/12))-1))**(LeaseUp['YearsAfter']-ya+1))

            z = z + 1



        Managementfee[ya] = [(Input['Mgmt'] * Totalrevenue) / 12] * 12

        Totalother[ya] = [sum(vals) for vals in zip(
    Nursingother[ya],
    Food[ya],
    Foodother[ya],
    Housekeepingother[ya],
    Lifestylesother[ya],
    Maintenanceother[ya],
    Adminother[ya],
    Marketingother[ya],
    Utilities[ya],
    Proptax[ya],
    Managementfee[ya]
)]


        #Staffing Expense Calculations


        MonthBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        ManagerBenefits = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]




        #Stat Holiday pay as percentage of gross pay

        StatPercent = Input['Stat']

        s = 0

        while s < 12:

            MonthBenefits[s] = (1+Input['Benefits']+(StatHoliday[s]*StatPercent))
            ManagerBenefits[s] = (1+(Input['Benefits']+Input['RRSP']))


            s = s + 1


        #Monthly Staffing Cost


        Docmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0] 

        RNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        RPNmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        PSWmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        UCPmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        ExecChefmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Sousmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Cookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Servermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dietaidemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Prepcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Breakcookmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maitredmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Dishwashermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Laundrymonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintmanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestyleassistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Rectherapistmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Drivermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        EDmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Officemanagermonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Conciergemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]


        Nursingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Foodmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Housekeepingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Maintenancemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Lifestylemonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Marketingmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Adminmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]

        Managementmonth = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]









        #need to take away vacation pay from managers (stat done)

        for i in range(len(Docmonth)):

            Docmonth[i] = Doc[0] * adoc * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2)) 

            RNmonth[i] = RN[0] * arn * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))  

            RPNmonth[i] = RPN[0] * arpn * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            PSWmonth[i] = PSW[0] * apsw * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            UCPmonth[i] = UCP[0] * aucp * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))


            ExecChefmonth[i] = ExecChef[0] * aexecchef * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Sousmonth[i] = Sous[0] * asous * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Cookmonth[i] = Cook[0] * acook * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Servermonth[i] = Server[0] * aserver * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Dietaidemonth[i] = Dietaide[0] * adietaide * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Prepcookmonth[i] = Prepcook[0] * aprepcook * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Breakcookmonth[i] = Breakcook[0] * abreakcook * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Maitredmonth[i] = Maitred[0] * amaitred * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Dishwashermonth[i] = Dishwasher[0] * adishwasher * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Housekeepermonth[i] = Housekeeper[0] * ahousekeeper * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Laundrymonth[i] = Laundry[0] * alaundry * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Maintmanagermonth[i] = Maintmanager[0] * amaintmanager * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Maintassistmonth[i] = Maintassist[0] * amaintassist * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Lifestylemanagermonth[i] = Lifestylemanager[0] * alifestylemanager * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2)) 

            Lifestyleassistmonth[i] = Lifestyleassist[0] * alifestyleassist * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Rectherapistmonth[i] = Rectherapist[0] * arectherapist * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Drivermonth[i] = Driver[0] * adriver * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Marketermonth[i] = Marketer[0] * Marketer[1] * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            EDmonth[i] = ED[0] * aed * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Officemanagermonth[i] = Officemanager[0] * aofficemanager * ManagerBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))

            Conciergemonth[i] = Concierge[0] * aconcierge * MonthBenefits[i] * (DaysMonth[i]/14) * (1 + (Input['Staffinc'] / 2))


            Nursingmonth[i] = Docmonth[i] + RNmonth[i] + RPNmonth[i] + PSWmonth[i] + UCPmonth[i]

            Foodmonth[i] = ExecChefmonth[i] + Sousmonth[i] + Cookmonth[i] + Servermonth[i] + Dietaidemonth[i] + Prepcookmonth[i] + Breakcookmonth[i] + Maitredmonth[i] + Dishwashermonth[i] 

            Housekeepingmonth[i] = Housekeepermonth[i] + Laundrymonth[i]

            Maintenancemonth[i] = Maintmanagermonth[i] + Maintassistmonth[i]

            Lifestylemonth[i] = Lifestylemanagermonth[i] + Lifestyleassistmonth[i] + Rectherapistmonth[i] + Drivermonth[i]

            Marketingmonth[i] = Marketermonth[i]

            Adminmonth[i] = EDmonth[i] + Officemanagermonth[i] + Conciergemonth[i]

            if ((MonthRent[i] + (Secrevenue[i]) + (Resprevenue[i]) + (Carerevenue[i]) + (Otherrevenue[i]))*Input['Mgmt']) > Input['MinMgmt']:

                Managementmonth[i] = (MonthRent[i] + (Secrevenue[i]) + (Resprevenue[i]) + (Carerevenue[i]) + (Otherrevenue[i]))*Input['Mgmt']

            else:

                Managementmonth[i] = Input['MinMgmt']



            s = s + 1    




        #Nursing

        Doccost = Doc[0] * adoc * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        RNcost = RN[0] * arn * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2)) 

        RPNcost = RPN[0] * arpn * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        PSWcost = PSW[0] * apsw * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        UCPcost = UCP[0] * aucp * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        NursingSalaries = round(Doccost + RNcost + RPNcost + PSWcost + UCPcost, 0)


        #Food


        ExecChefcost = ExecChef[0] * aexecchef * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Souscost = Sous[0] * asous * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Cookcost = Cook[0] * acook * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Servercost = Server[0] * aserver * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Dietaidecost = Dietaide[0] * adietaide * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Prepcookcost = Prepcook[0] * aprepcook * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Breakcookcost = Breakcook[0] * abreakcook * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Maitredcost = Maitred[0] * amaitred * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Dishwashercost = Dishwasher[0] * adishwasher * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        FoodSalaries = round(ExecChefcost + Souscost + Cookcost + Servercost + Dietaidecost + Prepcookcost + Breakcookcost + Maitredcost + Dishwashercost, 0)


        #Housekeeping


        Housekeepercost = Housekeeper[0] * ahousekeeper * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Laundrycost = Laundry[0] * alaundry * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        HousekeepingSalaries = round(Housekeepercost + Laundrycost, 0)


        #Maintenance


        Maintmanagercost = Maintmanager[0] * amaintmanager * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Maintassistcost = Maintassist[0] * amaintassist * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        MaintenanceSalaries = round(Maintmanagercost + Maintassistcost, 0)


        #Lifestyles


        Lifestylemanagercost = Lifestylemanager[0] * alifestylemanager * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Lifestyleassistcost = Lifestyleassist[0] * alifestyleassist * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Rectherapistcost = Rectherapist[0] * arectherapist * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Drivercost = Driver[0] * adriver * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        LifestylesSalaries = round(Lifestylemanagercost + Lifestyleassistcost + Rectherapistcost + Drivercost, 0)


        #Marketing


        Marketercost = Marketer[0] * Marketer[1] * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        MarketingSalaries = round(Marketercost, 0)


        #Admin


        EDcost = ED[0] * aed * (1+(Input['Benefits'] + Input['RRSP'])) * 26 * (1 + (Input['Staffinc'] / 2))

        Officemanagercost = Officemanager[0] * aofficemanager * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))

        Conciergecost = Concierge[0] * aconcierge * (1+Input['Benefits']) * 26 * (1 + (Input['Staffinc'] / 2))


        AdminSalaries = round(EDcost + Officemanagercost + Conciergecost, 0)


        TotalSalaries = NursingSalaries + FoodSalaries + HousekeepingSalaries + LifestylesSalaries + MaintenanceSalaries + AdminSalaries + MarketingSalaries






        #source = wb.active


        #target = wb.active

        target = wb['yearly']

        target = wb.copy_worksheet(target)

        target.title = "Year "+str(Year)+" Stable"

        print("Writing to excel")



        target['A1'] = Input['Facilityname']
        target['A2'] = str(Input['Suitecount'])+" Units"
        target['A3'] = str(CurrentYear2) + " Stabilized Model"
        target['A4'] = ""
        target['A5'] = "Revenues"
        target['A6'] = ""
        target['A7'] = "Rent Revenue"
        target['A8'] = "Second Occupant"
        target['A9'] = "Respite"
        target['A10'] = "Additional Care"
        target['A11'] = "Other Revenue"
        target['A12'] = ""
        target['A13'] = "Total Revenue"
        target['A14'] = ""
        target['A15'] = ""
        target['A16'] = "Expenses"
        target['A17'] = ""
        target['A18'] = "Salaries and Wages"
        target['A19'] = ""
        target['A20'] = "Additional Care"
        target['A21'] = "Nursing"
        target['A22'] = "Food Service"
        target['A23'] = "Housekeeping"
        target['A24'] = "Lifestyles"
        target['A25'] = "Maintenance"
        target['A26'] = "Administration"
        target['A27'] = "Marketing"
        target['A28'] = ""
        target['A29'] = "Total Salaries and Wages"
        target['A30'] = ""
        target['A31'] = ""
        target['A32'] = "Other Expenses"
        target['A33'] = ""
        target['A34'] = "Nursing"
        target['A35'] = "Food Cost"
        target['A36'] = "Food Other"
        target['A37'] = "Housekeeping"
        target['A38'] = "Lifestyles"
        target['A39'] = "Maintenance"
        target['A40'] = "Administration"
        target['A41'] = "Marketing" 
        target['A42'] = "Utilities" 
        target['A43'] = "Property Taxes"
        target['A44'] = ""
        target['A45'] = "Total Other Expenses"
        target['A46'] = ""
        target['A47'] = "Management Fees"
        target['A48'] = ""
        target['A49'] = "Total Expenses"
        target['A50'] = ""
        target['A51'] = ""
        target['A52'] = "Net Operating Income"


        target['B7'] = Permrevenue
        target['B8'] = TotSecrevenue
        target['B9'] = TotResprevenue
        target['B10'] = TotCarerevenue
        target['B11'] = TotOtherrevenue
        target['B12'] = ""
        target['B13'] = "=SUM(B7:B11)"
        target['B14'] = ""
        target['B15'] = ""
        target['B16'] = ""
        target['B17'] = ""
        target['B18'] = ""
        target['B19'] = ""
        target['B20'] = sum(Addcare)
        target['B21'] = sum(Nursingmonth)
        target['B22'] = sum(Foodmonth)
        target['B23'] = sum(Housekeepingmonth)
        target['B24'] = sum(Lifestylemonth)
        target['B25'] = sum(Maintenancemonth)
        target['B26'] = sum(Adminmonth)
        target['B27'] = sum(Marketingmonth)
        target['B28'] = ""
        target['B29'] = "=SUM(B20:B27)"
        target['B30'] = ""
        target['B31'] = ""
        target['B32'] = ""
        target['B33'] = ""
        target['B34'] = sum(Nursingother[ya])
        target['B35'] = sum(Food[ya])
        target['B36'] = sum(Foodother[ya])
        target['B37'] = sum(Housekeepingother[ya])
        target['B38'] = sum(Lifestylesother[ya])
        target['B39'] = sum(Maintenanceother[ya])
        target['B40'] = sum(Adminother[ya])
        target['B41'] = sum(Marketingother[ya])
        target['B42'] = sum(Utilities[ya])
        target['B43'] = sum(Proptax[ya])
        target['B44'] = ""
        target['B45'] = "=SUM(B34:B43)"
        target['B46'] = ""
        target['B47'] = sum(Managementmonth)
        target['B48'] = ""
        target['B49'] = "=SUM(B29, B45, B47)"
        target['B50'] = ""
        target['B51'] = ""
        target['B52'] = "=B13-B49"




        #Set Starting Column

        x = 0

        while x < 12:

            counter = 3


            target[Column[x]+str(counter)] = Permoccupied
            counter += 1            
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = Month[x]+" "+str(CurrentYear2+Yearadj[x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(MonthRent[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Secrevenue[x])
            counter += 1
            target[Column[x]+str(counter)] = float(DaysMonth[x] *Respoccupied*aresprate)
            counter += 1
            target[Column[x]+str(counter)] = float(Carerevenue[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Otherrevenue[x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"7:"+Column[x]+"11)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(Addcare[ya][x] * (ResdaysMonth[x] / Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Nursingmonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Foodmonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Housekeepingmonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Lifestylemonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Maintenancemonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Adminmonth[x])
            counter += 1
            target[Column[x]+str(counter)] = float(Marketingmonth[x])
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"20:"+Column[x]+"27)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = float(Nursingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Food[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Foodother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Housekeepingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Lifestylesother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Maintenanceother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Adminother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Marketingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Utilities[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = float(Proptax[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"34:"+Column[x]+"43)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = Managementmonth[x]
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "=SUM("+Column[x]+"29, "+Column[x]+"45, "+Column[x]+"47)"
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = ""
            counter += 1
            target[Column[x]+str(counter)] = "="+Column[x]+"13-"+Column[x]+"49"


            counter = 3


            consol[get_column_letter(col)+str(counter)] = Permoccupied
            counter += 1            
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = Month[x]+" "+str(CurrentYear2+Yearadj[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(MonthRent[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Secrevenue[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(DaysMonth[x] *Respoccupied*aresprate)
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Carerevenue[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Otherrevenue[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"7:"+get_column_letter(col)+"11)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Addcare[ya][x] * (ResdaysMonth[x] / Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Nursingmonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Foodmonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Housekeepingmonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Lifestylemonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Maintenancemonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Adminmonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Marketingmonth[x])
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"20:"+get_column_letter(col)+"27)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Nursingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Food[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Foodother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Housekeepingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Lifestylesother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Maintenanceother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Adminother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Marketingother[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Utilities[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = float(Proptax[ya][x]*(ResdaysMonth[x]/Resdays))
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"34:"+get_column_letter(col)+"43)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = Managementmonth[x]
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "=SUM("+get_column_letter(col)+"29, "+get_column_letter(col)+"45, "+get_column_letter(col)+"47)"
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = ""
            counter += 1
            consol[get_column_letter(col)+str(counter)] = "="+get_column_letter(col)+"13-"+get_column_letter(col)+"49"



            col = col + 1

            x = x + 1








        #wb.create_sheet("Inputs")

        wb.create_sheet("Inputs "+str(Year))

        Inputs = wb['Inputs '+str(Year)]



        #Inputs = wb.active


        Inputs['A1'] = "Month"
        Inputs['A2'] = "Days in Month"
        Inputs['A3'] = ""
        Inputs['A4'] = "Perm Occupied"
        Inputs['A5'] = "Second Occupants"
        Inputs['A6'] = "Respite Occupants"
        Inputs['A7'] = ""
        Inputs['A8'] = "Resident Days"
        Inputs['A9'] = ""
        Inputs['A10'] = "Average Suite Rate"
        Inputs['A11'] = "Second Occupant Rate"
        Inputs['A12'] = "Respite Daily Rate"
        Inputs['A13'] = ""
        Inputs['A14'] = "Rental Revenue"
        Inputs['A15'] = "Second Occupant Revenue"
        Inputs['A16'] = "Respite Revenue"
        Inputs['A17'] = ""
        Inputs['A18'] = "Additional care PRD"
        Inputs['A19'] = "Other Revenue PRD"
        Inputs['A20'] = ""
        Inputs['A21'] = "Additional Care Revenue"
        Inputs['A22'] = "Other Revenue"
        Inputs['A23'] = ""
        Inputs['A24'] = "Total Revenue"
        Inputs['A25'] = ""
        Inputs['A26'] = "Additional Care Cost Percentage"
        Inputs['A27'] = "Additional Care Cost"
        Inputs['A28'] = ""
        Inputs['A29'] = "DoC Hours"
        Inputs['A30'] = "DoC Rate"
        Inputs['A31'] = "DoC Benefits"
        Inputs['A32'] = "DoC Cost"
        Inputs['A33'] = ""
        Inputs['A34'] = "RN Hours"
        Inputs['A35'] = "RN Rate"
        Inputs['A36'] = "RN Benefits"
        Inputs['A37'] = "RN Cost"
        Inputs['A38'] = ""
        Inputs['A39'] = "RPN Hours"
        Inputs['A40'] = "RPN Rate"
        Inputs['A41'] = "RPN Benefits"
        Inputs['A42'] = "RPN Cost"
        Inputs['A43'] = ""
        Inputs['A44'] = "PSW Hours"
        Inputs['A45'] = "PSW Rate"
        Inputs['A46'] = "PSW Benefits"
        Inputs['A47'] = "PSW Cost"
        Inputs['A48'] = ""
        Inputs['A49'] = "UCP Hours"
        Inputs['A50'] = "UCP Rate"
        Inputs['A51'] = "UCP Benefits"
        Inputs['A52'] = "UCP Cost"
        Inputs['A53'] = ""
        Inputs['A54'] = "Nursing Salaries"
        Inputs['A55'] = ""     
        Inputs['A56'] = "Exec Chef Hours"
        Inputs['A57'] = "Exec Chef Rate"
        Inputs['A58'] = "Exec Chef Benefits"
        Inputs['A59'] = "Exec Chef Cost"
        Inputs['A60'] = ""
        Inputs['A61'] = "Sous Chef Hours"
        Inputs['A62'] = "Sous Chef Rate"
        Inputs['A63'] = "Sous Chef Benefits"
        Inputs['A64'] = "Sous Chef Cost"
        Inputs['A65'] = ""
        Inputs['A66'] = "Cook Hours"
        Inputs['A67'] = "Cook Rate"
        Inputs['A68'] = "Cook Benefits"
        Inputs['A69'] = "Cook Cost"
        Inputs['A70'] = ""
        Inputs['A71'] = "Server Hours"
        Inputs['A72'] = "Server Rate"
        Inputs['A73'] = "Server Benefits"
        Inputs['A74'] = "Server Cost"
        Inputs['A75'] = ""
        Inputs['A76'] = "DietAide Hours"
        Inputs['A77'] = "DietAide Rate"
        Inputs['A78'] = "DietAide Benefits"
        Inputs['A79'] = "DietAide Cost"
        Inputs['A80'] = ""
        Inputs['A81'] = "Prep Cook Hours"
        Inputs['A82'] = "Prep Cook Rate"
        Inputs['A83'] = "Prep Cook Benefits"
        Inputs['A84'] = "Prep Cook Cost"
        Inputs['A85'] = ""
        Inputs['A86'] = "Breakfast Cook Hours"
        Inputs['A87'] = "Breakfast Cook Rate"
        Inputs['A88'] = "Breakfast Cook Benefits"
        Inputs['A89'] = "Breakfast Cook Cost"
        Inputs['A90'] = ""
        Inputs['A91'] = "Maitre'D Hours"
        Inputs['A92'] = "Maitre'D Rate"
        Inputs['A93'] = "Maitre'D Benefits"
        Inputs['A94'] = "Maitre'D Cost"
        Inputs['A95'] = ""
        Inputs['A96'] = "Dishwasher Hours"
        Inputs['A97'] = "Dishwasher Rate"
        Inputs['A98'] = "Dishwasher Benefits"
        Inputs['A99'] = "Dishwasher Cost"
        Inputs['A100'] = ""
        Inputs['A101'] = "Food Salaries"
        Inputs['A102'] = ""
        Inputs['A103'] = "Housekeeper Hours"
        Inputs['A104'] = "Housekeeper Rate"
        Inputs['A105'] = "Housekeeper Benefits"
        Inputs['A106'] = "Housekeeper Cost"
        Inputs['A107'] = ""
        Inputs['A108'] = "Laundry Hours"
        Inputs['A109'] = "Laundry Rate"
        Inputs['A110'] = "Laundry Benefits"
        Inputs['A111'] = "Laundry Cost"
        Inputs['A112'] = ""
        Inputs['A113'] = "Housekeeping Salaries"    
        Inputs['A114'] = ""
        Inputs['A115'] = "Maintenance Manager Hours"
        Inputs['A116'] = "Maintenance Manager Rate"
        Inputs['A117'] = "Maintenance Manager Benefits"
        Inputs['A118'] = "Maintenance Manager Cost"
        Inputs['A119'] = ""
        Inputs['A120'] = "Maintenance Assistant Hours"
        Inputs['A121'] = "Maintenance Assistant Rate"
        Inputs['A122'] = "Maintenance Assistant Benefits"
        Inputs['A123'] = "Maintenance Assistant Cost"
        Inputs['A124'] = ""
        Inputs['A125'] = "Maintenance Salaries"
        Inputs['A126'] = ""
        Inputs['A127'] = "Lifestyle Manager Hours"
        Inputs['A128'] = "Lifestyle Manager Rate"
        Inputs['A129'] = "Lifestyle Manager Benefits"
        Inputs['A130'] = "Lifestyle Manager Cost"
        Inputs['A131'] = ""
        Inputs['A132'] = "Lifestyle Assistant Hours"
        Inputs['A133'] = "Lifestyle Assistant Rate"
        Inputs['A134'] = "Lifestyle Assistant Benefits"
        Inputs['A135'] = "Lifestyle Assistant Cost"
        Inputs['A136'] = ""
        Inputs['A137'] = "Rec Therapist Hours"
        Inputs['A138'] = "Rec Therapist Rate"
        Inputs['A139'] = "Rec Therapist Benefits"
        Inputs['A140'] = "Rec Therapist Cost"
        Inputs['A141'] = ""
        Inputs['A142'] = "Driver Hours"
        Inputs['A143'] = "Driver Rate"
        Inputs['A144'] = "Driver Benefits"
        Inputs['A145'] = "Driver Cost"
        Inputs['A146'] = ""
        Inputs['A147'] = "Lifestyles Salaries"
        Inputs['A148'] = ""
        Inputs['A149'] = "Marketer Hours"
        Inputs['A150'] = "Marketer Rate"
        Inputs['A151'] = "Marketer Benefits"
        Inputs['A152'] = "Marketer Cost"
        Inputs['A153'] = ""
        Inputs['A154'] = "Marketing Salaries"
        Inputs['A155'] = ""
        Inputs['A156'] = "ED Hours"
        Inputs['A157'] = "ED Rate"
        Inputs['A158'] = "ED Benefits"
        Inputs['A159'] = "ED Cost"
        Inputs['A160'] = ""
        Inputs['A161'] = "Office Manager Hours"
        Inputs['A162'] = "Office Manager Rate"
        Inputs['A163'] = "Office Manager Benefits"
        Inputs['A164'] = "Office Manager Cost"
        Inputs['A165'] = ""
        Inputs['A166'] = "Concierge Hours"
        Inputs['A167'] = "Concierge Rate"
        Inputs['A168'] = "Concierge Benefits"
        Inputs['A169'] = "Concierge Cost"
        Inputs['A170'] = ""
        Inputs['A171'] = "Administration Salaries"
        Inputs['A172'] = ""
        Inputs['A173'] = "Total Salaries and Wages"
        Inputs['A174'] = ""
        Inputs['A175'] = "Nursing Other PRD"
        Inputs['A176'] = "Nursing Other Expenses"
        Inputs['A177'] = ""
        Inputs['A178'] = "Food Cost PRD"
        Inputs['A179'] = "Food Cost"
        Inputs['A180'] = ""
        Inputs['A181'] = "Food - Other PRD"
        Inputs['A182'] = "Food - Other Cost"
        Inputs['A183'] = ""
        Inputs['A184'] = "Housekeeping Other PRD"
        Inputs['A185'] = "Housekeeping Cost"
        Inputs['A186'] = ""
        Inputs['A187'] = "Lifestyle Other PRD"
        Inputs['A188'] = "Lifestyle Cost"
        Inputs['A189'] = ""
        Inputs['A190'] = "Maintenance Other PRD"
        Inputs['A191'] = "Maintenance Cost"
        Inputs['A192'] = ""
        Inputs['A193'] = "Admin Other PRD"
        Inputs['A194'] = "Admin Cost"
        Inputs['A195'] = ""
        Inputs['A196'] = "Marketing Other PRD"
        Inputs['A197'] = "Marketing Cost"
        Inputs['A198'] = ""
        Inputs['A199'] = "Utilities PRD"
        Inputs['A200'] = "Utilities Cost"
        Inputs['A201'] = ""
        Inputs['A202'] = "Property Tax PRD"
        Inputs['A203'] = "Property Tax Cost"
        Inputs['A204'] = ""
        Inputs['A205'] = "Total Other Expenses"
        Inputs['A206'] = ""
        Inputs['A207'] = "Management Fee Percentage"
        Inputs['A208'] = "Management Fee"
        Inputs['A209'] = ""
        Inputs['A210'] = "Net Operating Income"


        x = 0

        while x < 12:

            counter = 1


            Inputs[Column[x]+str(counter)] = Month[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = DaysMonth[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Permoccupied
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Secoccupied
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Respoccupied
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "=("+str(Column[x])+"2*"+str(Column[x])+"4)+("+str(Column[x])+"2*"+str(Column[x])+"5)+("+str(Column[x])+"2*"+str(Column[x])+"6)"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = AvgRate[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = asecrate
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aresprate
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"4*"+str(Column[x])+"10"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"5*"+str(Column[x])+"11"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"6*"+str(Column[x])+"2*"+str(Column[x])+"12"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = adcare
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = otherinc
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"18"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"19"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"14+"+str(Column[x])+"15+"+str(Column[x])+"16+"+str(Column[x])+"21+"+str(Column[x])+"22"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Input['Addcarecost']
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"21*"+str(Column[x])+"26"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Doc[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = adoc*(1 + (Input['Staffinc'] / 2)) 
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"29*"+str(Column[x])+"30*"+str(Column[x])+"31"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = RN[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = arn*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"34*"+str(Column[x])+"35*"+str(Column[x])+"36"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = RPN[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = arpn*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"39*"+str(Column[x])+"40*"+str(Column[x])+"41"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = PSW[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = apsw*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"44*"+str(Column[x])+"45*"+str(Column[x])+"46"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = UCP[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aucp*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"49*"+str(Column[x])+"50*"+str(Column[x])+"51"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"32+"+str(Column[x])+"37+"+str(Column[x])+"42+"+str(Column[x])+"47+"+str(Column[x])+"52"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ExecChef[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aexecchef*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"56*"+str(Column[x])+"57*"+str(Column[x])+"58"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Sous[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = asous*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"61*"+str(Column[x])+"62*"+str(Column[x])+"63"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Cook[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = acook*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"66*"+str(Column[x])+"67*"+str(Column[x])+"68"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Server[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aserver*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"71*"+str(Column[x])+"72*"+str(Column[x])+"73"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Dietaide[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = adietaide*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"76*"+str(Column[x])+"77*"+str(Column[x])+"78"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Prepcook[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aprepcook*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"81*"+str(Column[x])+"82*"+str(Column[x])+"83"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Breakcook[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = abreakcook*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"86*"+str(Column[x])+"87*"+str(Column[x])+"88"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Maitred[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = amaitred*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"91*"+str(Column[x])+"92*"+str(Column[x])+"93"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Dishwasher[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = adishwasher*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"96*"+str(Column[x])+"97*"+str(Column[x])+"98"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"59+"+str(Column[x])+"64+"+str(Column[x])+"69+"+str(Column[x])+"74+"+str(Column[x])+"79+"+str(Column[x])+"84+"+str(Column[x])+"89+"+str(Column[x])+"94+"+str(Column[x])+"99"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Housekeeper[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ahousekeeper*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"103*"+str(Column[x])+"104*"+str(Column[x])+"105"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Laundry[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = alaundry*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"108*"+str(Column[x])+"109*"+str(Column[x])+"110"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"106+"+str(Column[x])+"111"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Maintmanager[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = amaintmanager*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"115*"+str(Column[x])+"116*"+str(Column[x])+"117"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Maintassist[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = amaintassist*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"120*"+str(Column[x])+"121*"+str(Column[x])+"122"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"118+"+str(Column[x])+"123"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Lifestylemanager[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = alifestylemanager*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"127*"+str(Column[x])+"128*"+str(Column[x])+"129"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Lifestyleassist[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = alifestyleassist*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"132*"+str(Column[x])+"133*"+str(Column[x])+"134"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Rectherapist[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = arectherapist*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"137*"+str(Column[x])+"138*"+str(Column[x])+"139"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Driver[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = adriver*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"142*"+str(Column[x])+"143*"+str(Column[x])+"144"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"130+"+str(Column[x])+"135+"+str(Column[x])+"140+"+str(Column[x])+"145"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Marketer[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Marketer[1]*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"149*"+str(Column[x])+"150*"+str(Column[x])+"151"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"152"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ED[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aed*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"156*"+str(Column[x])+"157*"+str(Column[x])+"158"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Officemanager[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aofficemanager*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ManagerBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"161*"+str(Column[x])+"162*"+str(Column[x])+"163"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Concierge[0]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = aconcierge*(1 + (Input['Staffinc'] / 2))
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = MonthBenefits[x]
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"166*"+str(Column[x])+"167*"+str(Column[x])+"168"+"*("+str(DaysMonth[x]/14)+")"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"159+"+str(Column[x])+"164+"+str(Column[x])+"169"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"54+"+str(Column[x])+"101+"+str(Column[x])+"113+"+str(Column[x])+"125+"+str(Column[x])+"147+"+str(Column[x])+"154+"+str(Column[x])+"171+"+str(Column[x])+"27"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = nursing
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"175"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = foodcost
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"178"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = foodother
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"181"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = housekeeping
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"184"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = PRD['Lifestyles']
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"187"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = maintenance
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"190"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = admin
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"193"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = marketing
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"196"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = utility
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"199"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = proptax
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"8*"+str(Column[x])+"202"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"176+"+str(Column[x])+"179+"+str(Column[x])+"182+"+str(Column[x])+"185+"+str(Column[x])+"188+"+str(Column[x])+"191+"+str(Column[x])+"194+"+str(Column[x])+"197+"+str(Column[x])+"200+"+str(Column[x])+"203"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = Input['Mgmt']
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24*"+str(Column[x])+"207"
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = ""
            counter = counter + 1
            Inputs[Column[x]+str(counter)] = "="+str(Column[x])+"24-"+str(Column[x])+"205-"+str(Column[x])+"208-"+str(Column[x])+"173"


            x = x + 1




        Year = Year + 1
        CurrentYear = CurrentYear + 1 

        ya = ya - 1        
    #wb.save("QuickModel.xlsx")


    #Remove blank template sheet

    #consheet = wb['consol']
    yearsheet = wb['yearly']

    #wb.remove_sheet(consheet)    
    wb.remove_sheet(yearsheet)  

    wb.save(Input['Facilityname']+" "+str(CurrentYear2-LeaseUp['YearsAfter']) +" Stable " +str(LeaseUp['Years'])+"-"+str(LeaseUp['YearsAfter'])+".xlsx")
    print("Saved as "+Input['Facilityname']+" "+str(CurrentYear2-LeaseUp['YearsAfter']) +" Stable " +str(LeaseUp['Years'])+"-"+str(LeaseUp['YearsAfter'])+".xlsx")
    wb = load_workbook(filename = 'QuickModel.xlsx')        



#
#Menu system starts here
#


import tkinter as tk

class Application(tk.Frame):
    def __init__(self, master=None):
        super().__init__(master)
        self.pack()
        self.create_widgets()

    def create_widgets(self):



        #General Inputs

        self.res_inputlabel = tk.Label(self, text="General Inputs")
        self.res_inputlabel.grid(row=0)

        self.res_namelabel = tk.Label(self, text="Facility Name")
        self.res_namelabel.grid(row=1)

        self.res_name = tk.Entry(self)
        self.res_name.insert(0, Input['Facilityname'])
        self.res_name.grid(row=1, column=1)


        self.var3 = tk.StringVar()
        self.var3.set(Input['Year'])


        self.res_yearlabel = tk.Label(self, text="Stable Year")
        self.res_yearlabel.grid(row=2)

        self.res_yearlabel2 = tk.Label(self, textvariable=self.var3)
        self.res_yearlabel2.grid(row=2, column=1)


        self.res_suitecountlabel = tk.Label(self, text="Number of Suites")
        self.res_suitecountlabel.grid(row=3)

        self.res_suitecount = tk.Entry(self)
        self.res_suitecount.insert(0, Input['Suitecount'])
        self.res_suitecount.grid(row=3, column=1)

        self.res_alsuitecountlabel = tk.Label(self, text="AL Suites")
        self.res_alsuitecountlabel.grid(row=4)

        self.res_alsuitecount = tk.Entry(self)
        self.res_alsuitecount.insert(0, Input['ALsuites'])
        self.res_alsuitecount.grid(row=4, column=1)

        self.res_alhourslabel = tk.Label(self, text="AL Daily Hours")
        self.res_alhourslabel.grid(row=5)

        self.res_alhours = tk.Entry(self)
        self.res_alhours.insert(0, Input['ALdaily'])
        self.res_alhours.grid(row=5, column=1)


        self.res_suiteratelabel = tk.Label(self, text="Average Monthly Rate")
        self.res_suiteratelabel.grid(row=6)

        self.rate = tk.StringVar()
        self.rate.set(Input['Rate'])

        self.res_suiterate = tk.Entry(self, textvariable=self.rate)
        self.res_suiterate.grid(row=6, column=1)

        self.res_alratelabel = tk.Label(self, text="AL Rate")
        self.res_alratelabel.grid(row=7)

        self.alrate = tk.StringVar()
        self.alrate.set(Input['ALRate'])

        self.res_alrate = tk.Entry(self, textvariable=self.alrate)
        self.res_alrate.grid(row=7, column=1)


        self.res_secratelabel = tk.Label(self, text="2nd Occ Monthly Rate")
        self.res_secratelabel.grid(row=8)

        self.secrate = tk.StringVar()
        self.secrate.set(Input['SecRate'])

        self.res_secrate = tk.Entry(self, textvariable=self.secrate)
        self.res_secrate.grid(row=8, column=1)


        self.res_respratelabel = tk.Label(self, text="Respite Daily Rate")
        self.res_respratelabel.grid(row=9)

        self.resprate = tk.StringVar()
        self.resprate.set(Input['RespRate'])

        self.res_resprate = tk.Entry(self, textvariable=self.resprate)
        self.res_resprate.grid(row=9, column=1)



        self.res_inputlabel = tk.Label(self, text="Occupancy")
        self.res_inputlabel.grid(row=10)



        self.res_permocclabel = tk.Label(self, text="Perm Occupancy %")
        self.res_permocclabel.grid(row=11)

        self.res_permocc = tk.Entry(self)
        self.res_permocc.insert(0, Input['Permocc'])
        self.res_permocc.grid(row=11, column=1)



        self.res_secocclabel = tk.Label(self, text="2nd Occupancy %")
        self.res_secocclabel.grid(row=12)

        self.res_secocc = tk.Entry(self)
        self.res_secocc.insert(0, Input['Secocc'])
        self.res_secocc.grid(row=12, column=1)


        self.res_respocclabel = tk.Label(self, text="Respite Daily Occupancy")
        self.res_respocclabel.grid(row=13)

        self.res_respocc = tk.Entry(self)
        self.res_respocc.insert(0, Input['Respocc'])
        self.res_respocc.grid(row=13, column=1)




        self.res_inputlabel = tk.Label(self, text="Benefits %")
        self.res_inputlabel.grid(row=14)


        #Benefits before Stat Holiday and Mgr RRSP%



        self.res_benefitslabel = tk.Label(self, text="Total Benefits %")
        self.res_benefitslabel.grid(row=15)


        self.var2 = tk.StringVar()
        self.var2.set(Input['Benefits'])


        self.res_benefits = tk.Label(self, text=self.var2.get())
        #self.res_benefits.grid(row=15, column=1)        


        self.res_RRSPlabel = tk.Label(self, text="Mgr RRSP %")
        self.res_RRSPlabel.grid(row=16)

        self.res_RRSP = tk.Entry(self)
        self.res_RRSP.insert(0, Input['RRSP'])
        self.res_RRSP.grid(row=16, column=1)


        self.res_vaclabel = tk.Label(self, text="Vacation %")
        self.res_vaclabel.grid(row=17)

        self.res_vac = tk.Entry(self)
        self.res_vac.insert(0, Input['Vac'])
        self.res_vac.grid(row=17, column=1)

        self.res_sicklabel = tk.Label(self, text="Sick %")
        self.res_sicklabel.grid(row=18)

        self.res_sick = tk.Entry(self)
        self.res_sick.insert(0, Input['Sick'])
        self.res_sick.grid(row=18, column=1)

        self.res_statlabel = tk.Label(self, text="Stat Holiday %")
        self.res_statlabel.grid(row=19)

        self.res_stat = tk.Entry(self)
        self.res_stat.insert(0, Input['Stat'])
        self.res_stat.grid(row=19, column=1)

        self.res_cpplabel = tk.Label(self, text="CPP %")
        self.res_cpplabel.grid(row=20)

        self.res_cpp = tk.Entry(self)
        self.res_cpp.insert(0, Input['CPP'])
        self.res_cpp.grid(row=20, column=1)

        self.res_eilabel = tk.Label(self, text="EI %")
        self.res_eilabel.grid(row=21)

        self.res_ei = tk.Entry(self)
        self.res_ei.insert(0, Input['EI'])
        self.res_ei.grid(row=21, column=1)

        self.res_ehtlabel = tk.Label(self, text="EHT %")
        self.res_ehtlabel.grid(row=22)

        self.res_eht = tk.Entry(self)
        self.res_eht.insert(0, Input['EHT'])
        self.res_eht.grid(row=22, column=1)

        self.res_wsiblabel = tk.Label(self, text="WSIB %")
        self.res_wsiblabel.grid(row=23)

        self.res_wsib = tk.Entry(self)
        self.res_wsib.insert(0, Input['WSIB'])
        self.res_wsib.grid(row=23, column=1)


        self.res_healthlabel = tk.Label(self, text="Health %")
        self.res_healthlabel.grid(row=24)

        self.res_health = tk.Entry(self)
        self.res_health.insert(0, Input['Health'])
        self.res_health.grid(row=24, column=1)


        self.res_dentallabel = tk.Label(self, text="Dental %")
        self.res_dentallabel.grid(row=25)

        self.res_dental = tk.Entry(self)
        self.res_dental.insert(0, Input['Dental'])
        self.res_dental.grid(row=25, column=1)

        self.res_lifelabel = tk.Label(self, text="Life %")
        self.res_lifelabel.grid(row=26)

        self.res_life = tk.Entry(self)
        self.res_life.insert(0, Input['Life'])
        self.res_life.grid(row=26, column=1)

        self.res_staffmealslabel = tk.Label(self, text="Staff Meals %")
        self.res_staffmealslabel.grid(row=27)

        self.res_staffmeals = tk.Entry(self)
        self.res_staffmeals.insert(0, Input['StaffMeals'])
        self.res_staffmeals.grid(row=27, column=1)

        self.res_ltdlabel = tk.Label(self, text="LTD %")
        self.res_ltdlabel.grid(row=28)

        self.res_ltd = tk.Entry(self)
        self.res_ltd.insert(0, Input['LTD'])
        self.res_ltd.grid(row=28, column=1)

        self.res_uniformlabel = tk.Label(self, text="Uniform %")
        self.res_uniformlabel.grid(row=29)

        self.res_uniform = tk.Entry(self)
        self.res_uniform.insert(0, Input['Uniform'])
        self.res_uniform.grid(row=29, column=1)

        self.res_hsalabel = tk.Label(self, text="HSA %")
        self.res_hsalabel.grid(row=30)

        self.res_hsa = tk.Entry(self)
        self.res_hsa.insert(0, Input['HSA'])
        self.res_hsa.grid(row=30, column=1)

        self.res_inputpercentlabel = tk.Label(self, text="Input %")
        self.res_inputpercentlabel.grid(row=31)


        self.res_addcarecostlabel = tk.Label(self, text="Additional Care %")
        self.res_addcarecostlabel.grid(row=32)

        self.res_addcarecost = tk.Entry(self)
        self.res_addcarecost.insert(0, Input['Addcarecost'])
        self.res_addcarecost.grid(row=32, column=1)


        self.res_rentinclabel = tk.Label(self, text="Rent Increase %")
        self.res_rentinclabel.grid(row=33)

        self.res_rentinc = tk.Entry(self)
        self.res_rentinc.insert(0, Input['Rentinc'])
        self.res_rentinc.grid(row=33, column=1)


        self.res_staffinclabel = tk.Label(self, text="Staff Increase %")
        self.res_staffinclabel.grid(row=34)

        self.res_staffinc = tk.Entry(self)
        self.res_staffinc.insert(0, Input['Staffinc'])
        self.res_staffinc.grid(row=34, column=1) 


        self.res_otherinclabel = tk.Label(self, text="Other Increase %")
        self.res_otherinclabel.grid(row=35)

        self.res_otherinc = tk.Entry(self)
        self.res_otherinc.insert(0, Input['Otherinc'])
        self.res_otherinc.grid(row=35, column=1)


        self.res_mgmtlabel = tk.Label(self, text="Management Fee %")
        self.res_mgmtlabel.grid(row=36)

        self.res_mgmt = tk.Entry(self)
        self.res_mgmt.insert(0, Input['Mgmt'])
        self.res_mgmt.grid(row=36, column=1)


        self.res_leaseuplabel = tk.Label(self, text="Lease Up Info")
        self.res_leaseuplabel.grid(row=37)


        self.res_leaseyearslabel = tk.Label(self, text="Years (including stable)")
        self.res_leaseyearslabel.grid(row=38)

        self.res_leaseyears = tk.Entry(self)
        self.res_leaseyears.insert(0, LeaseUp['Years'])
        self.res_leaseyears.grid(row=38, column=1)


        self.res_leaseyearsafterlabel = tk.Label(self, text="Years After Stable")
        self.res_leaseyearsafterlabel.grid(row=38, column=2)

        self.res_leaseyearsafter = tk.Entry(self)
        self.res_leaseyearsafter.insert(0, LeaseUp['YearsAfter'])
        self.res_leaseyearsafter.grid(row=38, column=3)


        self.res_startocclabel = tk.Label(self, text="Starting Occupancy")
        self.res_startocclabel.grid(row=39)

        self.res_startocc = tk.Entry(self)
        self.res_startocc.insert(0, LeaseUp['m1'])
        self.res_startocc.grid(row=39, column=1)

        OPTIONS = [
        "Custom",
        "StraightLine"
        ]

        self.var1 = tk.StringVar()
        self.var1.set(LeaseUp['FillType'])


        self.res_leasestylelabel = tk.Label(self, text="Lease Up Style")
        self.res_leasestylelabel.grid(row=40)

        self.res_leasestyle = tk.OptionMenu(self, self.var1, *OPTIONS)
        self.res_leasestyle.grid(row=40, column=1)

        MONTHS = [
        "Jan",
        "Feb",
        "Mar",
        "Apr",
        "May",
        "Jun",
        "Jul",
        "Aug",
        "Sep",
        "Oct",
        "Nov",
        "Dec",       
        ]

        self.startmonth = tk.StringVar()
        self.startmonth.set(Input['Startmonth'])

        self.res_startmonthlabel = tk.Label(self, text="Starting Month")
        self.res_startmonthlabel.grid(row=40, column=2)

        self.res_startmonth = tk.OptionMenu(self, self.startmonth, *MONTHS)
        self.res_startmonth.grid(row=40, column=3)


        #Custom Lease Up Input


        self.res_year1lease = tk.Label(self, text="Year 1 Lease Up")
        self.res_year1lease.grid(row=41, column=0)

        #Month one is covered by starting occupancy box

        #self.res_m1 = tk.Entry(self)
        #self.res_m1.insert(0, LeaseUp['m1'])
        #self.res_m1.grid(row=41, column=0)        

        self.res_m2 = tk.Entry(self)
        self.res_m2.insert(0, LeaseUp['m2'])
        self.res_m2.grid(row=41, column=2, pady=(10,0))

        self.res_m3 = tk.Entry(self)
        self.res_m3.insert(0, LeaseUp['m3'])
        self.res_m3.grid(row=41, column=3, pady=(10,0))

        self.res_m4 = tk.Entry(self)
        self.res_m4.insert(0, LeaseUp['m4'])
        self.res_m4.grid(row=41, column=4, pady=(10,0))

        self.res_m5 = tk.Entry(self)
        self.res_m5.insert(0, LeaseUp['m5'])
        self.res_m5.grid(row=41, column=5, pady=(10,0))        

        self.res_m6 = tk.Entry(self)
        self.res_m6.insert(0, LeaseUp['m6'])
        self.res_m6.grid(row=41, column=6, pady=(10,0))

        self.res_m7 = tk.Entry(self)
        self.res_m7.insert(0, LeaseUp['m7'])
        self.res_m7.grid(row=41, column=7, pady=(10,0))

        self.res_m8 = tk.Entry(self)
        self.res_m8.insert(0, LeaseUp['m8'])
        self.res_m8.grid(row=41, column=8, pady=(10,0))

        self.res_m9 = tk.Entry(self)
        self.res_m9.insert(0, LeaseUp['m9'])
        self.res_m9.grid(row=41, column=9, pady=(10,0))        

        self.res_m10 = tk.Entry(self)
        self.res_m10.insert(0, LeaseUp['m10'])
        self.res_m10.grid(row=41, column=10, pady=(10,0))

        self.res_m11 = tk.Entry(self)
        self.res_m11.insert(0, LeaseUp['m11'])
        self.res_m11.grid(row=41, column=11, pady=(10,0))

        self.res_m12 = tk.Entry(self)
        self.res_m12.insert(0, LeaseUp['m12'])
        self.res_m12.grid(row=41, column=12, pady=(10,0))


        self.res_year2lease = tk.Label(self, text="Year 2 Lease Up")
        self.res_year2lease.grid(row=42, column=0)

        self.res_m13 = tk.Entry(self)
        self.res_m13.insert(0, LeaseUp['m13'])
        self.res_m13.grid(row=42, column=1)        

        self.res_m14 = tk.Entry(self)
        self.res_m14.insert(0, LeaseUp['m14'])
        self.res_m14.grid(row=42, column=2)

        self.res_m15 = tk.Entry(self)
        self.res_m15.insert(0, LeaseUp['m15'])
        self.res_m15.grid(row=42, column=3)

        self.res_m16 = tk.Entry(self)
        self.res_m16.insert(0, LeaseUp['m16'])
        self.res_m16.grid(row=42, column=4)

        self.res_m17 = tk.Entry(self)
        self.res_m17.insert(0, LeaseUp['m17'])
        self.res_m17.grid(row=42, column=5)        

        self.res_m18 = tk.Entry(self)
        self.res_m18.insert(0, LeaseUp['m18'])
        self.res_m18.grid(row=42, column=6)

        self.res_m19 = tk.Entry(self)
        self.res_m19.insert(0, LeaseUp['m19'])
        self.res_m19.grid(row=42, column=7)

        self.res_m20 = tk.Entry(self)
        self.res_m20.insert(0, LeaseUp['m20'])
        self.res_m20.grid(row=42, column=8)

        self.res_m21 = tk.Entry(self)
        self.res_m21.insert(0, LeaseUp['m21'])
        self.res_m21.grid(row=42, column=9)        

        self.res_m22 = tk.Entry(self)
        self.res_m22.insert(0, LeaseUp['m22'])
        self.res_m22.grid(row=42, column=10)

        self.res_m23 = tk.Entry(self)
        self.res_m23.insert(0, LeaseUp['m23'])
        self.res_m23.grid(row=42, column=11)

        self.res_m24 = tk.Entry(self)
        self.res_m24.insert(0, LeaseUp['m24'])
        self.res_m24.grid(row=42, column=12)



        self.res_year3lease = tk.Label(self, text="Year 3 Lease Up")
        self.res_year3lease.grid(row=43, column=0)

        self.res_m25 = tk.Entry(self)
        self.res_m25.insert(0, LeaseUp['m25'])
        self.res_m25.grid(row=43, column=1)        

        self.res_m26 = tk.Entry(self)
        self.res_m26.insert(0, LeaseUp['m26'])
        self.res_m26.grid(row=43, column=2)

        self.res_m27 = tk.Entry(self)
        self.res_m27.insert(0, LeaseUp['m27'])
        self.res_m27.grid(row=43, column=3)

        self.res_m28 = tk.Entry(self)
        self.res_m28.insert(0, LeaseUp['m28'])
        self.res_m28.grid(row=43, column=4)

        self.res_m29 = tk.Entry(self)
        self.res_m29.insert(0, LeaseUp['m29'])
        self.res_m29.grid(row=43, column=5)        

        self.res_m30 = tk.Entry(self)
        self.res_m30.insert(0, LeaseUp['m30'])
        self.res_m30.grid(row=43, column=6)

        self.res_m31 = tk.Entry(self)
        self.res_m31.insert(0, LeaseUp['m31'])
        self.res_m31.grid(row=43, column=7)

        self.res_m32 = tk.Entry(self)
        self.res_m32.insert(0, LeaseUp['m32'])
        self.res_m32.grid(row=43, column=8)

        self.res_m33 = tk.Entry(self)
        self.res_m33.insert(0, LeaseUp['m33'])
        self.res_m33.grid(row=43, column=9)        

        self.res_m34 = tk.Entry(self)
        self.res_m34.insert(0, LeaseUp['m34'])
        self.res_m34.grid(row=43, column=10)

        self.res_m35 = tk.Entry(self)
        self.res_m35.insert(0, LeaseUp['m35'])
        self.res_m35.grid(row=43, column=11)

        self.res_m36 = tk.Entry(self)
        self.res_m36.insert(0, LeaseUp['m36'])
        self.res_m36.grid(row=43, column=12)


        self.res_year4lease = tk.Label(self, text="Year 4 Lease Up")
        self.res_year4lease.grid(row=44, column=0)

        self.res_m37 = tk.Entry(self)
        self.res_m37.insert(0, LeaseUp['m37'])
        self.res_m37.grid(row=44, column=1)        

        self.res_m38 = tk.Entry(self)
        self.res_m38.insert(0, LeaseUp['m38'])
        self.res_m38.grid(row=44, column=2)

        self.res_m39 = tk.Entry(self)
        self.res_m39.insert(0, LeaseUp['m39'])
        self.res_m39.grid(row=44, column=3)

        self.res_m40 = tk.Entry(self)
        self.res_m40.insert(0, LeaseUp['m40'])
        self.res_m40.grid(row=44, column=4)

        self.res_m41 = tk.Entry(self)
        self.res_m41.insert(0, LeaseUp['m41'])
        self.res_m41.grid(row=44, column=5)        

        self.res_m42 = tk.Entry(self)
        self.res_m42.insert(0, LeaseUp['m42'])
        self.res_m42.grid(row=44, column=6)

        self.res_m43 = tk.Entry(self)
        self.res_m43.insert(0, LeaseUp['m43'])
        self.res_m43.grid(row=44, column=7)

        self.res_m44 = tk.Entry(self)
        self.res_m44.insert(0, LeaseUp['m44'])
        self.res_m44.grid(row=44, column=8)

        self.res_m45 = tk.Entry(self)
        self.res_m45.insert(0, LeaseUp['m45'])
        self.res_m45.grid(row=44, column=9)        

        self.res_m46 = tk.Entry(self)
        self.res_m46.insert(0, LeaseUp['m46'])
        self.res_m46.grid(row=44, column=10)

        self.res_m47 = tk.Entry(self)
        self.res_m47.insert(0, LeaseUp['m47'])
        self.res_m47.grid(row=44, column=11)

        self.res_m48 = tk.Entry(self)
        self.res_m48.insert(0, LeaseUp['m48'])
        self.res_m48.grid(row=44, column=12)

        #Staffing Model

        self.res_hourslabel = tk.Label(self, text="Biweekly Hours")
        self.res_hourslabel.grid(row=0, column=3)

        self.res_ratelabel = tk.Label(self, text="Hourly Rate")
        self.res_ratelabel.grid(row=0, column=4)

        self.res_doclabel = tk.Label(self, text="Director of Care")
        self.res_doclabel.grid(row=1, column=2)

        self.res_dochours = tk.Entry(self)
        self.res_dochours.insert(0, Doc[0])
        self.res_dochours.grid(row=1, column=3)

        self.docrate = tk.StringVar()
        self.docrate.set(Doc[1])

        self.res_docrate = tk.Entry(self, textvariable=self.docrate)
        self.res_docrate.grid(row=1, column=4)

        self.res_rnlabel = tk.Label(self, text="RN")
        self.res_rnlabel.grid(row=2, column=2)

        self.res_rnhours = tk.Entry(self)
        self.res_rnhours.insert(0, RN[0])
        self.res_rnhours.grid(row=2, column=3)

        self.rnrate = tk.StringVar()
        self.rnrate.set(RN[1])

        self.res_rnrate = tk.Entry(self, textvariable=self.rnrate)
        self.res_rnrate.grid(row=2, column=4)

        self.res_rpnlabel = tk.Label(self, text="RPN")
        self.res_rpnlabel.grid(row=3, column=2)

        self.res_rpnhours = tk.Entry(self)
        self.res_rpnhours.insert(0, RPN[0])
        self.res_rpnhours.grid(row=3, column=3)

        self.rpnrate = tk.StringVar()
        self.rpnrate.set(RPN[1])

        self.res_rpnrate = tk.Entry(self, textvariable=self.rpnrate)
        self.res_rpnrate.grid(row=3, column=4)

        self.res_pswlabel = tk.Label(self, text="PSW")
        self.res_pswlabel.grid(row=4, column=2)

        self.res_pswhours = tk.Entry(self)
        self.res_pswhours.insert(0, PSW[0])
        self.res_pswhours.grid(row=4, column=3)

        self.pswrate = tk.StringVar()
        self.pswrate.set(PSW[1])

        self.res_pswrate = tk.Entry(self, textvariable=self.pswrate)
        self.res_pswrate.grid(row=4, column=4)

        self.res_ucplabel = tk.Label(self, text="UCP")
        self.res_ucplabel.grid(row=5, column=2)

        self.res_ucphours = tk.Entry(self)
        self.res_ucphours.insert(0, UCP[0])
        self.res_ucphours.grid(row=5, column=3)

        self.ucprate = tk.StringVar()
        self.ucprate.set(UCP[1])

        self.res_ucprate = tk.Entry(self, textvariable=self.ucprate)
        self.res_ucprate.grid(row=5, column=4)


        self.res_cheflabel = tk.Label(self, text="Chef")
        self.res_cheflabel.grid(row=7, column=2)

        self.res_chefhours = tk.Entry(self)
        self.res_chefhours.insert(0, ExecChef[0])
        self.res_chefhours.grid(row=7, column=3)

        self.chefrate = tk.StringVar()
        self.chefrate.set(ExecChef[1])

        self.res_chefrate = tk.Entry(self, textvariable=self.chefrate)
        self.res_chefrate.grid(row=7, column=4)


        self.res_souslabel = tk.Label(self, text="Sous Chef")
        self.res_souslabel.grid(row=8, column=2)

        self.res_soushours = tk.Entry(self)
        self.res_soushours.insert(0, Sous[0])
        self.res_soushours.grid(row=8, column=3)

        self.sousrate = tk.StringVar()
        self.sousrate.set(Sous[1])

        self.res_sousrate = tk.Entry(self, textvariable=self.sousrate)
        self.res_sousrate.grid(row=8, column=4)


        self.res_cooklabel = tk.Label(self, text="Cook")
        self.res_cooklabel.grid(row=9, column=2)

        self.res_cookhours = tk.Entry(self)
        self.res_cookhours.insert(0, Cook[0])
        self.res_cookhours.grid(row=9, column=3)

        self.cookrate = tk.StringVar()
        self.cookrate.set(Cook[1])

        self.res_cookrate = tk.Entry(self, textvariable=self.cookrate)
        self.res_cookrate.grid(row=9, column=4)

        self.res_serverlabel = tk.Label(self, text="Server")
        self.res_serverlabel.grid(row=10, column=2)

        self.res_serverhours = tk.Entry(self)
        self.res_serverhours.insert(0, Server[0])
        self.res_serverhours.grid(row=10, column=3)

        self.serverrate = tk.StringVar()
        self.serverrate.set(Server[1])

        self.res_serverrate = tk.Entry(self, textvariable=self.serverrate)
        self.res_serverrate.grid(row=10, column=4)

        self.res_dietaidelabel = tk.Label(self, text="Dietary Aide")
        self.res_dietaidelabel.grid(row=11, column=2)

        self.res_dietaidehours = tk.Entry(self)
        self.res_dietaidehours.insert(0, Dietaide[0])
        self.res_dietaidehours.grid(row=11, column=3)

        self.dietaiderate = tk.StringVar()
        self.dietaiderate.set(Dietaide[1])

        self.res_dietaiderate = tk.Entry(self, textvariable=self.dietaiderate)
        self.res_dietaiderate.grid(row=11, column=4)

        self.res_prepcooklabel = tk.Label(self, text="Prep Cook")
        self.res_prepcooklabel.grid(row=12, column=2)

        self.res_prepcookhours = tk.Entry(self)
        self.res_prepcookhours.insert(0, Prepcook[0])
        self.res_prepcookhours.grid(row=12, column=3)

        self.prepcookrate = tk.StringVar()
        self.prepcookrate.set(Prepcook[1])

        self.res_prepcookrate = tk.Entry(self, textvariable=self.prepcookrate)
        self.res_prepcookrate.grid(row=12, column=4)

        self.res_breakcooklabel = tk.Label(self, text="Breakfast Cook")
        self.res_breakcooklabel.grid(row=13, column=2)

        self.res_breakcookhours = tk.Entry(self)
        self.res_breakcookhours.insert(0, Breakcook[0])
        self.res_breakcookhours.grid(row=13, column=3)

        self.breakcookrate = tk.StringVar()
        self.breakcookrate.set(Breakcook[1])

        self.res_breakcookrate = tk.Entry(self, textvariable=self.breakcookrate)
        self.res_breakcookrate.grid(row=13, column=4)

        self.res_maitredlabel = tk.Label(self, text="MaitreD")
        self.res_maitredlabel.grid(row=14, column=2)

        self.res_maitredhours = tk.Entry(self)
        self.res_maitredhours.insert(0, Maitred[0])
        self.res_maitredhours.grid(row=14, column=3)

        self.maitredrate = tk.StringVar()
        self.maitredrate.set(Maitred[1])

        self.res_maitredrate = tk.Entry(self, textvariable=self.maitredrate)
        self.res_maitredrate.grid(row=14, column=4)

        self.res_dishwasherlabel = tk.Label(self, text="Dishwasher")
        self.res_dishwasherlabel.grid(row=15, column=2)

        self.res_dishwasherhours = tk.Entry(self)
        self.res_dishwasherhours.insert(0, Dishwasher[0])
        self.res_dishwasherhours.grid(row=15, column=3)

        self.dishwasherrate = tk.StringVar()
        self.dishwasherrate.set(Dishwasher[1])

        self.res_dishwasherrate = tk.Entry(self, textvariable=self.dishwasherrate)
        self.res_dishwasherrate.grid(row=15, column=4)

        self.res_housekeeperlabel = tk.Label(self, text="Housekeeper")
        self.res_housekeeperlabel.grid(row=17, column=2)

        self.res_housekeeperhours = tk.Entry(self)
        self.res_housekeeperhours.insert(0, Housekeeper[0])
        self.res_housekeeperhours.grid(row=17, column=3)

        self.housekeeperrate = tk.StringVar()
        self.housekeeperrate.set(Housekeeper[1])

        self.res_housekeeperrate = tk.Entry(self, textvariable=self.housekeeperrate)
        self.res_housekeeperrate.grid(row=17, column=4)

        self.res_laundrylabel = tk.Label(self, text="Laundry")
        self.res_laundrylabel.grid(row=18, column=2)

        self.res_laundryhours = tk.Entry(self)
        self.res_laundryhours.insert(0, Laundry[0])
        self.res_laundryhours.grid(row=18, column=3)

        self.laundryrate = tk.StringVar()
        self.laundryrate.set(Laundry[1])

        self.res_laundryrate = tk.Entry(self, textvariable=self.laundryrate)
        self.res_laundryrate.grid(row=18, column=4)

        self.res_maintmanagerlabel = tk.Label(self, text="Maintenance Manager")
        self.res_maintmanagerlabel.grid(row=20, column=2)

        self.res_maintmanagerhours = tk.Entry(self)
        self.res_maintmanagerhours.insert(0, Maintmanager[0])
        self.res_maintmanagerhours.grid(row=20, column=3)

        self.maintmanagerrate = tk.StringVar()
        self.maintmanagerrate.set(Maintmanager[1])

        self.res_maintmanagerrate = tk.Entry(self, textvariable=self.maintmanagerrate)
        self.res_maintmanagerrate.grid(row=20, column=4)

        self.res_maintassistlabel = tk.Label(self, text="Maint Assistant")
        self.res_maintassistlabel.grid(row=21, column=2)

        self.res_maintassisthours = tk.Entry(self)
        self.res_maintassisthours.insert(0, Maintassist[0])
        self.res_maintassisthours.grid(row=21, column=3)

        self.maintassistrate = tk.StringVar()
        self.maintassistrate.set(Maintassist[1])

        self.res_maintassistrate = tk.Entry(self, textvariable=self.maintassistrate)
        self.res_maintassistrate.grid(row=21, column=4)

        self.res_lifestylemanagerlabel = tk.Label(self, text="Lifestyle Manager")
        self.res_lifestylemanagerlabel.grid(row=23, column=2)

        self.res_lifestylemanagerhours = tk.Entry(self)
        self.res_lifestylemanagerhours.insert(0, Lifestylemanager[0])
        self.res_lifestylemanagerhours.grid(row=23, column=3)

        self.lifestylemanagerrate = tk.StringVar()
        self.lifestylemanagerrate.set(Lifestylemanager[1])

        self.res_lifestylemanagerrate = tk.Entry(self, textvariable=self.lifestylemanagerrate)
        self.res_lifestylemanagerrate.grid(row=23, column=4)

        self.res_lifestyleassistlabel = tk.Label(self, text="Lifestyle Assist")
        self.res_lifestyleassistlabel.grid(row=24, column=2)

        self.res_lifestyleassisthours = tk.Entry(self)
        self.res_lifestyleassisthours.insert(0, Lifestyleassist[0])
        self.res_lifestyleassisthours.grid(row=24, column=3)

        self.lifestyleassistrate = tk.StringVar()
        self.lifestyleassistrate.set(Lifestyleassist[1])

        self.res_lifestyleassistrate = tk.Entry(self, textvariable=self.lifestyleassistrate)
        self.res_lifestyleassistrate.grid(row=24, column=4)

        self.res_rectherapistlabel = tk.Label(self, text="Recreational Therapist")
        self.res_rectherapistlabel.grid(row=25, column=2)

        self.res_rectherapisthours = tk.Entry(self)
        self.res_rectherapisthours.insert(0, Rectherapist[0])
        self.res_rectherapisthours.grid(row=25, column=3)

        self.rectherapistrate = tk.StringVar()
        self.rectherapistrate.set(Rectherapist[1])

        self.res_rectherapistrate = tk.Entry(self, textvariable=self.rectherapistrate)
        self.res_rectherapistrate.grid(row=25, column=4)

        self.res_driverlabel = tk.Label(self, text="Driver")
        self.res_driverlabel.grid(row=26, column=2)

        self.res_driverhours = tk.Entry(self)
        self.res_driverhours.insert(0, Driver[0])
        self.res_driverhours.grid(row=26, column=3)

        self.driverrate = tk.StringVar()
        self.driverrate.set(Driver[1])

        self.res_driverrate = tk.Entry(self, textvariable=self.driverrate)
        self.res_driverrate.grid(row=26, column=4)

        self.res_marketerlabel = tk.Label(self, text="Marketing Manager")
        self.res_marketerlabel.grid(row=28, column=2)

        self.res_marketerhours = tk.Entry(self)
        self.res_marketerhours.insert(0, Marketer[0])
        self.res_marketerhours.grid(row=28, column=3)

        self.marketerrate = tk.StringVar()
        self.marketerrate.set(Marketer[1])

        self.res_marketerrate = tk.Entry(self, textvariable=self.marketerrate)
        self.res_marketerrate.grid(row=28, column=4)

        self.res_edlabel = tk.Label(self, text="Executive Director")
        self.res_edlabel.grid(row=30, column=2)

        self.res_edhours = tk.Entry(self)
        self.res_edhours.insert(0, ED[0])
        self.res_edhours.grid(row=30, column=3)

        self.edrate = tk.StringVar()
        self.edrate.set(ED[1])

        self.res_edrate = tk.Entry(self, textvariable=self.edrate)
        self.res_edrate.grid(row=30, column=4)

        self.res_officelabel = tk.Label(self, text="Office Manager")
        self.res_officelabel.grid(row=31, column=2)

        self.res_officehours = tk.Entry(self)
        self.res_officehours.insert(0, Officemanager[0])
        self.res_officehours.grid(row=31, column=3)

        self.officerate = tk.StringVar()
        self.officerate.set(Officemanager[1])

        self.res_officerate = tk.Entry(self, textvariable=self.officerate)
        self.res_officerate.grid(row=31, column=4)

        self.res_conciergelabel = tk.Label(self, text="Concierge")
        self.res_conciergelabel.grid(row=32, column=2)

        self.res_conciergehours = tk.Entry(self)
        self.res_conciergehours.insert(0, Concierge[0])
        self.res_conciergehours.grid(row=32, column=3)

        self.conciergerate = tk.StringVar()
        self.conciergerate.set(Concierge[1])

        self.res_conciergerate = tk.Entry(self, textvariable=self.conciergerate)
        self.res_conciergerate.grid(row=32, column=4)


        #PRD Inputs

        self.res_prdlabel = tk.Label(self, text="PRD")
        self.res_prdlabel.grid(row=0, column=6)



        self.res_addcarelabel = tk.Label(self, text="Additional Care")
        self.res_addcarelabel.grid(row=1, column=5)

        self.addc = tk.StringVar()
        self.addc.set(PRD['Addcare'])

        self.res_addcare = tk.Entry(self, textvariable=self.addc)
        self.res_addcare.grid(row=1, column=6)

        self.res_otherincomelabel = tk.Label(self, text="Other Income")
        self.res_otherincomelabel.grid(row=2, column=5)

        self.otherincome = tk.StringVar()
        self.otherincome.set(PRD['Otherincome'])

        self.res_otherincome = tk.Entry(self, textvariable=self.otherincome)
        self.res_otherincome.grid(row=2, column=6)

        self.res_nursinglabel = tk.Label(self, text="Nursing")
        self.res_nursinglabel.grid(row=3, column=5)

        self.nursing = tk.StringVar()
        self.nursing.set(PRD['Nursing'])
        self.res_nursing = tk.Entry(self, textvariable=self.nursing)
        self.res_nursing.grid(row=3, column=6)

        self.res_foodcostlabel = tk.Label(self, text="Food Cost")
        self.res_foodcostlabel.grid(row=4, column=5)

        self.foodcost = tk.StringVar()
        self.foodcost.set(PRD['Foodcost'])

        self.res_foodcost = tk.Entry(self, textvariable=self.foodcost)
        self.res_foodcost.grid(row=4, column=6)

        self.res_foodotherlabel = tk.Label(self, text="Food Other")
        self.res_foodotherlabel.grid(row=5, column=5)

        self.foodother = tk.StringVar()
        self.foodother.set(PRD['Foodother'])

        self.res_foodother = tk.Entry(self, textvariable=self.foodother)
        self.res_foodother.grid(row=5, column=6)

        self.res_housekeepinglabel = tk.Label(self, text="Housekeeping")
        self.res_housekeepinglabel.grid(row=6, column=5)

        self.housekeeping = tk.StringVar()
        self.housekeeping.set(PRD['Housekeeping'])

        self.res_housekeeping = tk.Entry(self, textvariable=self.housekeeping)
        self.res_housekeeping.grid(row=6, column=6) 

        self.res_lifestyleslabel = tk.Label(self, text="Lifestyles")
        self.res_lifestyleslabel.grid(row=7, column=5)

        self.lifestyles = tk.StringVar()
        self.lifestyles.set(PRD['Lifestyles'])

        self.res_lifestyles = tk.Entry(self, textvariable=self.lifestyles)
        self.res_lifestyles.grid(row=7, column=6)                 

        self.res_maintenancelabel = tk.Label(self, text="Maintenance")
        self.res_maintenancelabel.grid(row=8, column=5)

        self.maintenance = tk.StringVar()
        self.maintenance.set(PRD['Maintenance'])

        self.res_maintenance = tk.Entry(self, textvariable=self.maintenance)
        self.res_maintenance.grid(row=8, column=6)   

        self.res_adminlabel = tk.Label(self, text="Administration")
        self.res_adminlabel.grid(row=9, column=5)

        self.admin = tk.StringVar()
        self.admin.set(PRD['Admin'])

        self.res_admin = tk.Entry(self, textvariable=self.admin)
        self.res_admin.grid(row=9, column=6)

        self.res_marketinglabel = tk.Label(self, text="Marketing")
        self.res_marketinglabel.grid(row=10, column=5)

        self.marketing = tk.StringVar()
        self.marketing.set(PRD['Marketing'])

        self.res_marketing = tk.Entry(self, textvariable=self.marketing)
        self.res_marketing.grid(row=10, column=6) 

        self.res_utilitylabel = tk.Label(self, text="Utilities")
        self.res_utilitylabel.grid(row=11, column=5)

        self.utility = tk.StringVar()
        self.utility.set(PRD['Utility'])

        self.res_utility = tk.Entry(self, textvariable=self.utility)
        self.res_utility.grid(row=11, column=6)

        self.res_proptaxlabel = tk.Label(self, text="Property Taxes")
        self.res_proptaxlabel.grid(row=12, column=5)

        self.proptax = tk.StringVar()
        self.proptax.set(PRD['Proptax'])

        self.res_proptax = tk.Entry(self, textvariable=self.proptax)
        self.res_proptax.grid(row=12, column=6)

        self.res_minmgmtlabel = tk.Label(self, text="Min Month MGMT Fee")
        self.res_minmgmtlabel.grid(row=14, column=5)

        self.minmgmt = tk.StringVar()
        self.minmgmt.set(Input['MinMgmt'])

        self.res_minmgmt = tk.Entry(self, textvariable=self.minmgmt)
        self.res_minmgmt.grid(row=14, column=6)



        #Buttons

        self.res_gen = tk.Button(self)
        self.res_gen["text"] = "Generate Model"
        self.res_gen["command"] = self.res_go
        self.res_gen.grid(row=35, column=3)

        self.res_yearup = tk.Button(self)
        self.res_yearup["text"] = "Model Year Up"
        self.res_yearup["command"] = self.res_up
        self.res_yearup.grid(row=36, column=3)

        self.res_yeardown = tk.Button(self)
        self.res_yeardown["text"] = "Model Year Down"
        self.res_yeardown["command"] = self.res_down
        self.res_yeardown.grid(row=37, column=3)

        self.quit = tk.Button(self, text="QUIT", fg="red",
                              command=root.destroy)
        #self.quit.pack(side="bottom")





    def res_go(self):

        global Input
        global LeaseUp

        global Doc
        global RN
        global RPN
        global PSW
        global UCP
        global ExecChef
        global Sous
        global Cook
        global Server
        global Dietaide
        global Prepcook
        global Breakcook
        global Maitred
        global Dishwasher
        global Housekeeper
        global Laundry
        global Maintmanager
        global Maintassist
        global Lifestylemanager
        global Lifestyleassist
        global Rectherapist
        global Driver
        global Marketer
        global ED
        global Officemanager
        global Concierge

        global PRD

        global wb

        Input['Facilityname'] = self.res_name.get()
        Input['Suitecount'] = int(self.res_suitecount.get())
        Input['ALsuites'] = int(self.res_alsuitecount.get())
        Input['ALdaily'] = float(self.res_alhours.get())
        Input['Rate'] = float(self.res_suiterate.get())  
        Input['ALRate'] = float(self.res_alrate.get())       
        Input['SecRate'] = float(self.res_secrate.get())
        Input['RespRate'] = float(self.res_resprate.get())
        Input['Permocc'] = float(self.res_permocc.get())
        Input['Secocc'] = float(self.res_secocc.get())
        Input['Respocc'] = float(self.res_respocc.get())
        Input['RRSP'] = float(self.res_RRSP.get())
        Input['Vac'] = float(self.res_vac.get())
        Input['Sick'] = float(self.res_sick.get())
        Input['Stat'] = float(self.res_stat.get())
        Input['CPP'] = float(self.res_cpp.get())
        Input['EI'] = float(self.res_ei.get())
        Input['EHT'] = float(self.res_eht.get())
        Input['WSIB'] = float(self.res_wsib.get())
        Input['Health'] = float(self.res_health.get())
        Input['Dental'] = float(self.res_dental.get())
        Input['Life'] = float(self.res_life.get())
        Input['StaffMeals'] = float(self.res_staffmeals.get())
        Input['LTD'] = float(self.res_ltd.get())
        Input['Uniform'] = float(self.res_uniform.get())
        Input['HSA'] = float(self.res_hsa.get())
        Input['Addcarecost'] = float(self.res_addcarecost.get())
        Input['Rentinc'] = float(self.res_rentinc.get())
        Input['Staffinc'] = float(self.res_staffinc.get())
        Input['Otherinc'] = float(self.res_otherinc.get())
        Input['Mgmt'] = float(self.res_mgmt.get())
        LeaseUp['Years'] = int(self.res_leaseyears.get())
        LeaseUp['YearsAfter'] = int(self.res_leaseyearsafter.get())
        LeaseUp['m1'] = float(self.res_startocc.get())
        LeaseUp['FillType'] = self.var1.get()
        Input['Startmonth'] = self.startmonth.get()
        Input['MinMgmt'] = float(self.minmgmt.get())
        #Skipping m1 since that was set previously
        #custom lease up

        LeaseUp['m2'] = float(self.res_m2.get())
        LeaseUp['m3'] = float(self.res_m3.get())
        LeaseUp['m4'] = float(self.res_m4.get())
        LeaseUp['m5'] = float(self.res_m5.get())
        LeaseUp['m6'] = float(self.res_m6.get())
        LeaseUp['m7'] = float(self.res_m7.get())
        LeaseUp['m8'] = float(self.res_m8.get())
        LeaseUp['m9'] = float(self.res_m9.get())
        LeaseUp['m10'] = float(self.res_m10.get())
        LeaseUp['m11'] = float(self.res_m11.get())
        LeaseUp['m12'] = float(self.res_m12.get())
        LeaseUp['m13'] = float(self.res_m13.get())
        LeaseUp['m14'] = float(self.res_m14.get())
        LeaseUp['m15'] = float(self.res_m15.get())
        LeaseUp['m16'] = float(self.res_m16.get())
        LeaseUp['m17'] = float(self.res_m17.get())
        LeaseUp['m18'] = float(self.res_m18.get())
        LeaseUp['m19'] = float(self.res_m19.get())
        LeaseUp['m20'] = float(self.res_m20.get())
        LeaseUp['m21'] = float(self.res_m21.get())
        LeaseUp['m22'] = float(self.res_m22.get())
        LeaseUp['m23'] = float(self.res_m23.get())
        LeaseUp['m24'] = float(self.res_m24.get())
        LeaseUp['m25'] = float(self.res_m25.get())
        LeaseUp['m26'] = float(self.res_m26.get())
        LeaseUp['m27'] = float(self.res_m27.get())
        LeaseUp['m28'] = float(self.res_m28.get())
        LeaseUp['m29'] = float(self.res_m29.get())
        LeaseUp['m30'] = float(self.res_m30.get())
        LeaseUp['m31'] = float(self.res_m31.get())
        LeaseUp['m32'] = float(self.res_m32.get())
        LeaseUp['m33'] = float(self.res_m33.get())
        LeaseUp['m34'] = float(self.res_m34.get())
        LeaseUp['m35'] = float(self.res_m35.get())
        LeaseUp['m36'] = float(self.res_m36.get())
        LeaseUp['m37'] = float(self.res_m25.get())
        LeaseUp['m38'] = float(self.res_m26.get())
        LeaseUp['m39'] = float(self.res_m27.get())
        LeaseUp['m40'] = float(self.res_m28.get())
        LeaseUp['m41'] = float(self.res_m29.get())
        LeaseUp['m42'] = float(self.res_m30.get())
        LeaseUp['m43'] = float(self.res_m31.get())
        LeaseUp['m44'] = float(self.res_m32.get())
        LeaseUp['m45'] = float(self.res_m33.get())
        LeaseUp['m46'] = float(self.res_m34.get())
        LeaseUp['m47'] = float(self.res_m35.get())
        LeaseUp['m48'] = float(self.res_m36.get())

        #Staffing

        Doc[0] = float(self.res_dochours.get())
        Doc[1] = float(self.res_docrate.get())

        RN[0] = float(self.res_rnhours.get())
        RN[1] = float(self.res_rnrate.get()) 

        RPN[0] = float(self.res_rpnhours.get())
        RPN[1] = float(self.res_rpnrate.get())

        PSW[0] = float(self.res_pswhours.get())
        PSW[1] = float(self.res_pswrate.get())

        UCP[0] = float(self.res_ucphours.get())
        UCP[1] = float(self.res_ucprate.get())

        ExecChef[0] = float(self.res_chefhours.get())
        ExecChef[1] = float(self.res_chefrate.get())

        Sous[0] = float(self.res_soushours.get())
        Sous[1] = float(self.res_sousrate.get())

        Cook[0] = float(self.res_cookhours.get())
        Cook[1] = float(self.res_cookrate.get())

        Server[0] = float(self.res_serverhours.get())
        Server[1] = float(self.res_serverrate.get())

        Dietaide[0] = float(self.res_dietaidehours.get())
        Dietaide[1] = float(self.res_dietaiderate.get())

        Prepcook[0] = float(self.res_prepcookhours.get())
        Prepcook[1] = float(self.res_prepcookrate.get())

        Breakcook[0] = float(self.res_breakcookhours.get())
        Breakcook[1] = float(self.res_breakcookrate.get())

        Maitred[0] = float(self.res_maitredhours.get())
        Maitred[1] = float(self.res_maitredrate.get())

        Dishwasher[0] = float(self.res_dishwasherhours.get())
        Dishwasher[1] = float(self.res_dishwasherrate.get())

        Housekeeper[0] = float(self.res_housekeeperhours.get())
        Housekeeper[1] = float(self.res_housekeeperrate.get())

        Laundry[0] = float(self.res_laundryhours.get())
        Laundry[1] = float(self.res_laundryrate.get())

        Maintmanager[0] = float(self.res_maintmanagerhours.get())
        Maintmanager[1] = float(self.res_maintmanagerrate.get())

        Maintassist[0] = float(self.res_maintassisthours.get())
        Maintassist[1] = float(self.res_maintassistrate.get())

        Lifestylemanager[0] = float(self.res_lifestylemanagerhours.get())
        Lifestylemanager[1] = float(self.res_lifestylemanagerrate.get())

        Lifestyleassist[0] = float(self.res_lifestyleassisthours.get())
        Lifestyleassist[1] = float(self.res_lifestyleassistrate.get())

        Rectherapist[0] = float(self.res_rectherapisthours.get())
        Rectherapist[1] = float(self.res_rectherapistrate.get())

        Driver[0] = float(self.res_driverhours.get())
        Driver[1] = float(self.res_driverrate.get())

        Marketer[0] = float(self.res_marketerhours.get())
        Marketer[1] = float(self.res_marketerrate.get())

        ED[0] = float(self.res_edhours.get())
        ED[1] = float(self.res_edrate.get())

        Officemanager[0] = float(self.res_officehours.get())
        Officemanager[1] = float(self.res_officerate.get())

        Concierge[0] = float(self.res_conciergehours.get())
        Concierge[1] = float(self.res_conciergerate.get())


        #PRD

        PRD['Addcare'] = float(self.res_addcare.get())
        PRD['Otherincome'] = float(self.res_otherincome.get())
        PRD['Nursing'] = float(self.res_nursing.get())
        PRD['Foodcost'] = float(self.res_foodcost.get())
        PRD['Foodother'] = float(self.res_foodother.get())
        PRD['Housekeeping'] = float(self.res_housekeeping.get())
        PRD['Lifestyles'] = float(self.res_lifestyles.get())
        PRD['Maintenance'] = float(self.res_maintenance.get())
        PRD['Admin'] = float(self.res_admin.get())
        PRD['Marketing'] = float(self.res_marketing.get())
        PRD['Utility'] = float(self.res_utility.get())
        PRD['Proptax'] = float(self.res_proptax.get())

        #Benefits Recalc

        Input['Benefits'] = float(Input['Vac'])+float(Input['Sick'])+float(Input['CPP'])+float(Input['EI'])+float(Input['EHT'])+float(Input['WSIB'])+float(Input['Health'])+float(Input['Dental'])+float(Input['Life'])+float(Input['StaffMeals'])+float(Input['LTD'])+float(Input['Uniform'])+float(Input['HSA'])



        #Show benefits on GUI

        print("STAFF MEALS")
        print(Input['StaffMeals'])

        self.res_benefits.configure(textvariable=Input['Benefits'])
        self.res_benefits.grid(row=15, column=1)


        #Load Template in case new file is now in memory


        # Saving the objects:

        with open('objs.pickle', 'wb') as f:  # Python 3: open(..., 'wb')
            pickle.dump([PRD, Input, LeaseUp, Doc, RN, RPN, PSW, UCP, ExecChef, Sous, Cook, Server, Dietaide, Prepcook, Breakcook, Maitred, Dishwasher, Housekeeper, Laundry, Maintmanager, Maintassist, Lifestylemanager, Lifestyleassist, Rectherapist, Driver, Marketer, ED, Officemanager, Concierge], f)

        print("Changes Saved")

        leaseupcalc()

        stablecalc()

        aftercalc()






        wb = load_workbook(filename = 'QuickModel.xlsx')
        print("Original workbook loaded")
        print(wb.get_sheet_names())
        #consol = wb.active
        col = 4


             #Getting back the objects:

        print("Loading Variables")
        with open('objs.pickle', 'rb') as f:  # Python 3: open(..., 'rb')
            PRD, Input, LeaseUp, Doc, RN, RPN, PSW, UCP, ExecChef, Sous, Cook, Server, Dietaide, Prepcook, Breakcook, Maitred, Dishwasher, Housekeeper, Laundry, Maintmanager, Maintassist, Lifestylemanager, Lifestyleassist, Rectherapist, Driver, Marketer, ED, Officemanager, Concierge = pickle.load(f)




    def res_up(self):

        Input['Facilityname'] = self.res_name.get()
        Input['Suitecount'] = int(self.res_suitecount.get())
        Input['ALsuites'] = int(self.res_alsuitecount.get())
        Input['ALdaily'] = float(self.res_alhours.get())
        Input['Rate'] = float(self.res_suiterate.get())  
        Input['ALRate'] = float(self.res_alrate.get())       
        Input['SecRate'] = float(self.res_secrate.get())
        Input['RespRate'] = float(self.res_resprate.get())
        Input['Permocc'] = float(self.res_permocc.get())
        Input['Secocc'] = float(self.res_secocc.get())
        Input['Respocc'] = float(self.res_respocc.get())
        Input['RRSP'] = float(self.res_RRSP.get())
        Input['Vac'] = float(self.res_vac.get())
        Input['Sick'] = float(self.res_sick.get())
        Input['Stat'] = float(self.res_stat.get())
        Input['CPP'] = float(self.res_cpp.get())
        Input['EI'] = float(self.res_ei.get())
        Input['EHT'] = float(self.res_eht.get())
        Input['WSIB'] = float(self.res_wsib.get())
        Input['Health'] = float(self.res_health.get())
        Input['Dental'] = float(self.res_dental.get())
        Input['Life'] = float(self.res_life.get())
        Input['StaffMeals'] = float(self.res_staffmeals.get())
        Input['LTD'] = float(self.res_ltd.get())
        Input['Uniform'] = float(self.res_uniform.get())
        Input['HSA'] = float(self.res_hsa.get())
        Input['Addcarecost'] = float(self.res_addcarecost.get())
        Input['Rentinc'] = float(self.res_rentinc.get())
        Input['Staffinc'] = float(self.res_staffinc.get())
        Input['Otherinc'] = float(self.res_otherinc.get())
        Input['Mgmt'] = float(self.res_mgmt.get())
        LeaseUp['Years'] = int(self.res_leaseyears.get())
        LeaseUp['m1'] = float(self.res_startocc.get())
        LeaseUp['FillType'] = self.var1.get()
        Input['Startmonth'] = self.startmonth.get()
        #Skipping m1 since that was set previously
        #custom lease up

        LeaseUp['m2'] = float(self.res_m2.get())
        LeaseUp['m3'] = float(self.res_m3.get())
        LeaseUp['m4'] = float(self.res_m4.get())
        LeaseUp['m5'] = float(self.res_m5.get())
        LeaseUp['m6'] = float(self.res_m6.get())
        LeaseUp['m7'] = float(self.res_m7.get())
        LeaseUp['m8'] = float(self.res_m8.get())
        LeaseUp['m9'] = float(self.res_m9.get())
        LeaseUp['m10'] = float(self.res_m10.get())
        LeaseUp['m11'] = float(self.res_m11.get())
        LeaseUp['m12'] = float(self.res_m12.get())
        LeaseUp['m13'] = float(self.res_m13.get())
        LeaseUp['m14'] = float(self.res_m14.get())
        LeaseUp['m15'] = float(self.res_m15.get())
        LeaseUp['m16'] = float(self.res_m16.get())
        LeaseUp['m17'] = float(self.res_m17.get())
        LeaseUp['m18'] = float(self.res_m18.get())
        LeaseUp['m19'] = float(self.res_m19.get())
        LeaseUp['m20'] = float(self.res_m20.get())
        LeaseUp['m21'] = float(self.res_m21.get())
        LeaseUp['m22'] = float(self.res_m22.get())
        LeaseUp['m23'] = float(self.res_m23.get())
        LeaseUp['m24'] = float(self.res_m24.get())
        LeaseUp['m25'] = float(self.res_m25.get())
        LeaseUp['m26'] = float(self.res_m26.get())
        LeaseUp['m27'] = float(self.res_m27.get())
        LeaseUp['m28'] = float(self.res_m28.get())
        LeaseUp['m29'] = float(self.res_m29.get())
        LeaseUp['m30'] = float(self.res_m30.get())
        LeaseUp['m31'] = float(self.res_m31.get())
        LeaseUp['m32'] = float(self.res_m32.get())
        LeaseUp['m33'] = float(self.res_m33.get())
        LeaseUp['m34'] = float(self.res_m34.get())
        LeaseUp['m35'] = float(self.res_m35.get())
        LeaseUp['m36'] = float(self.res_m36.get())
        LeaseUp['m37'] = float(self.res_m25.get())
        LeaseUp['m38'] = float(self.res_m26.get())
        LeaseUp['m39'] = float(self.res_m27.get())
        LeaseUp['m40'] = float(self.res_m28.get())
        LeaseUp['m41'] = float(self.res_m29.get())
        LeaseUp['m42'] = float(self.res_m30.get())
        LeaseUp['m43'] = float(self.res_m31.get())
        LeaseUp['m44'] = float(self.res_m32.get())
        LeaseUp['m45'] = float(self.res_m33.get())
        LeaseUp['m46'] = float(self.res_m34.get())
        LeaseUp['m47'] = float(self.res_m35.get())
        LeaseUp['m48'] = float(self.res_m36.get())

        #Staffing

        Doc[0] = float(self.res_dochours.get())
        Doc[1] = float(self.res_docrate.get())

        RN[0] = float(self.res_rnhours.get())
        RN[1] = float(self.res_rnrate.get()) 

        RPN[0] = float(self.res_rpnhours.get())
        RPN[1] = float(self.res_rpnrate.get())

        PSW[0] = float(self.res_pswhours.get())
        PSW[1] = float(self.res_pswrate.get())

        UCP[0] = float(self.res_ucphours.get())
        UCP[1] = float(self.res_ucprate.get())

        ExecChef[0] = float(self.res_chefhours.get())
        ExecChef[1] = float(self.res_chefrate.get())

        Sous[0] = float(self.res_soushours.get())
        Sous[1] = float(self.res_sousrate.get())

        Cook[0] = float(self.res_cookhours.get())
        Cook[1] = float(self.res_cookrate.get())

        Server[0] = float(self.res_serverhours.get())
        Server[1] = float(self.res_serverrate.get())

        Dietaide[0] = float(self.res_dietaidehours.get())
        Dietaide[1] = float(self.res_dietaiderate.get())

        Prepcook[0] = float(self.res_prepcookhours.get())
        Prepcook[1] = float(self.res_prepcookrate.get())

        Breakcook[0] = float(self.res_breakcookhours.get())
        Breakcook[1] = float(self.res_breakcookrate.get())

        Maitred[0] = float(self.res_maitredhours.get())
        Maitred[1] = float(self.res_maitredrate.get())

        Dishwasher[0] = float(self.res_dishwasherhours.get())
        Dishwasher[1] = float(self.res_dishwasherrate.get())

        Housekeeper[0] = float(self.res_housekeeperhours.get())
        Housekeeper[1] = float(self.res_housekeeperrate.get())

        Laundry[0] = float(self.res_laundryhours.get())
        Laundry[1] = float(self.res_laundryrate.get())

        Maintmanager[0] = float(self.res_maintmanagerhours.get())
        Maintmanager[1] = float(self.res_maintmanagerrate.get())

        Maintassist[0] = float(self.res_maintassisthours.get())
        Maintassist[1] = float(self.res_maintassistrate.get())

        Lifestylemanager[0] = float(self.res_lifestylemanagerhours.get())
        Lifestylemanager[1] = float(self.res_lifestylemanagerrate.get())

        Lifestyleassist[0] = float(self.res_lifestyleassisthours.get())
        Lifestyleassist[1] = float(self.res_lifestyleassistrate.get())

        Rectherapist[0] = float(self.res_rectherapisthours.get())
        Rectherapist[1] = float(self.res_rectherapistrate.get())

        Driver[0] = float(self.res_driverhours.get())
        Driver[1] = float(self.res_driverrate.get())

        Marketer[0] = float(self.res_marketerhours.get())
        Marketer[1] = float(self.res_marketerrate.get())

        ED[0] = float(self.res_edhours.get())
        ED[1] = float(self.res_edrate.get())

        Officemanager[0] = float(self.res_officehours.get())
        Officemanager[1] = float(self.res_officerate.get())

        Concierge[0] = float(self.res_conciergehours.get())
        Concierge[1] = float(self.res_conciergerate.get())


        #PRD

        PRD['Addcare'] = float(self.res_addcare.get())
        PRD['Otherincome'] = float(self.res_otherincome.get())
        PRD['Nursing'] = float(self.res_nursing.get())
        PRD['Foodcost'] = float(self.res_foodcost.get())
        PRD['Foodother'] = float(self.res_foodother.get())
        PRD['Housekeeping'] = float(self.res_housekeeping.get())
        PRD['Lifestyles'] = float(self.res_lifestyles.get())
        PRD['Maintenance'] = float(self.res_maintenance.get())
        PRD['Admin'] = float(self.res_admin.get())
        PRD['Marketing'] = float(self.res_marketing.get())
        PRD['Utility'] = float(self.res_utility.get())
        PRD['Proptax'] = float(self.res_proptax.get())

        #Benefits Recalc

        Input['Benefits'] = float(Input['Vac'])+float(Input['Sick'])+float(Input['CPP'])+float(Input['EI'])+float(Input['EHT'])+float(Input['WSIB'])+float(Input['Health'])+float(Input['Dental'])+float(Input['Life'])+float(Input['StaffMeals'])+float(Input['LTD'])+float(Input['Uniform'])+float(Input['HSA'])



        PRD['Addcare'] = round(PRD['Addcare'] * (1+Input['Otherinc']), 5)
        PRD['Otherincome'] = round(PRD['Otherincome'] * (1+Input['Otherinc']), 5)
        PRD['Nursing'] = round(PRD['Nursing'] * (1+Input['Otherinc']), 5)
        PRD['Foodcost'] = round(PRD['Foodcost'] * (1+Input['Otherinc']), 5)
        PRD['Foodother'] = round(PRD['Foodother'] * (1+Input['Otherinc']), 5)
        PRD['Housekeeping'] = round(PRD['Housekeeping'] * (1+Input['Otherinc']), 5)
        PRD['Lifestyles'] = round(PRD['Lifestyles'] * (1+Input['Otherinc']), 5)
        PRD['Maintenance'] = round(PRD['Maintenance'] * (1+Input['Otherinc']), 5)
        PRD['Admin'] = round(PRD['Admin'] * (1+Input['Otherinc']), 5)
        PRD['Marketing'] = round(PRD['Marketing'] * (1+Input['Otherinc']), 5)
        PRD['Utility'] = round(PRD['Utility'] * (1+Input['Otherinc']), 5)
        PRD['Proptax'] = round(PRD['Proptax'] * (1+Input['Otherinc']), 5)


        Doc[1] = round(Doc[1] * (1+Input['Staffinc']), 5)
        RN[1] = round(RN[1] * (1+Input['Staffinc']), 5) 
        RPN[1] = round(RPN[1] * (1+Input['Staffinc']), 5)
        PSW[1] = round(PSW[1] * (1+Input['Staffinc']), 5)
        UCP[1] = round(UCP[1] * (1+Input['Staffinc']), 5)
        ExecChef[1] = round(ExecChef[1] * (1+Input['Staffinc']), 5)
        Sous[1] = round(Sous[1] * (1+Input['Staffinc']), 5)
        Cook[1] = round(Cook[1] * (1+Input['Staffinc']), 5)
        Server[1] = round(Server[1] * (1+Input['Staffinc']), 5) 
        Dietaide[1] = round(Dietaide[1] * (1+Input['Staffinc']), 5) 
        Prepcook[1] = round(Prepcook[1] * (1+Input['Staffinc']), 5)
        Breakcook[1] = round(Breakcook[1] * (1+Input['Staffinc']), 5)
        Maitred[1] = round(Maitred[1] * (1+Input['Staffinc']), 5)
        Dishwasher[1] = round(Dishwasher[1] * (1+Input['Staffinc']), 5)
        Housekeeper[1] = round(Housekeeper[1] * (1+Input['Staffinc']), 5) 
        Laundry[1] = round(Laundry[1] * (1+Input['Staffinc']), 5)
        Maintmanager[1] = round(Maintmanager[1] * (1+Input['Staffinc']), 5)
        Maintassist[1] = round(Maintassist[1] * (1+Input['Staffinc']), 5)
        Lifestylemanager[1] = round(Lifestylemanager[1] * (1+Input['Staffinc']), 5)              
        Lifestyleassist[1] = round(Lifestyleassist[1] * (1+Input['Staffinc']), 5)
        Rectherapist[1] = round(Rectherapist[1] * (1+Input['Staffinc']), 5)              
        Driver[1] = round(Driver[1] * (1+Input['Staffinc']), 5)
        Marketer[1] = round(Marketer[1] * (1+Input['Staffinc']), 5)
        ED[1] = round(ED[1] * (1+Input['Staffinc']), 5)
        Officemanager[1] = round(Officemanager[1] * (1+Input['Staffinc']), 5) 
        Concierge[1] = round(Concierge[1] * (1+Input['Staffinc']), 5)

        Input['Rate'] = round(Input['Rate'] * (1+Input['Rentinc']), 5)
        Input['ALRate'] = round(Input['ALRate'] * (1+Input['Rentinc']), 5)
        Input['SecRate'] = round(Input['SecRate'] * (1+Input['Rentinc']), 5)
        Input['RespRate'] = round(Input['RespRate'] * (1+Input['Rentinc']), 5) 
 
        Input['Year'] = Input['Year'] + 1


        self.addc.set(PRD['Addcare'])
        self.otherincome.set(PRD['Otherincome'])
        self.nursing.set(PRD['Nursing'])
        self.foodcost.set(PRD['Foodcost'])
        self.foodother.set(PRD['Foodother'])
        self.housekeeping.set(PRD['Housekeeping'])
        self.lifestyles.set(PRD['Lifestyles'])
        self.maintenance.set(PRD['Maintenance'])
        self.admin.set(PRD['Admin'])
        self.marketing.set(PRD['Marketing'])
        self.utility.set(PRD['Utility'])
        self.proptax.set(PRD['Proptax'])        

        self.var3.set(Input['Year'])

        self.rate.set(Input['Rate'])
        self.alrate.set(Input['ALRate'])
        self.secrate.set(Input['SecRate'])
        self.resprate.set(Input['RespRate'])

        self.docrate.set(Doc[1])
        self.rnrate.set(RN[1])
        self.rpnrate.set(RPN[1])
        self.pswrate.set(PSW[1])
        self.ucprate.set(UCP[1])
        self.chefrate.set(ExecChef[1])
        self.sousrate.set(Sous[1])
        self.cookrate.set(Cook[1])
        self.serverrate.set(Server[1])
        self.dietaiderate.set(Dietaide[1])
        self.prepcookrate.set(Prepcook[1])
        self.breakcookrate.set(Breakcook[1])
        self.maitredrate.set(Maitred[1])
        self.dishwasherrate.set(Dishwasher[1])
        self.housekeeperrate.set(Housekeeper[1])
        self.laundryrate.set(Laundry[1])
        self.maintmanagerrate.set(Maintmanager[1])
        self.maintassistrate.set(Maintassist[1])
        self.lifestylemanagerrate.set(Lifestylemanager[1])
        self.lifestyleassistrate.set(Lifestyleassist[1])
        self.rectherapistrate.set(Rectherapist[1])
        self.driverrate.set(Driver[1])
        self.marketerrate.set(Marketer[1])
        self.edrate.set(ED[1])
        self.officerate.set(Officemanager[1])
        self.conciergerate.set(Concierge[1])



        self.update()





        with open('objs.pickle', 'wb') as f:  # Python 3: open(..., 'wb')
            pickle.dump([PRD, Input, LeaseUp, Doc, RN, RPN, PSW, UCP, ExecChef, Sous, Cook, Server, Dietaide, Prepcook, Breakcook, Maitred, Dishwasher, Housekeeper, Laundry, Maintmanager, Maintassist, Lifestylemanager, Lifestyleassist, Rectherapist, Driver, Marketer, ED, Officemanager, Concierge], f)



    def res_down(self):

        Input['Facilityname'] = self.res_name.get()
        Input['Suitecount'] = int(self.res_suitecount.get())
        Input['ALsuites'] = int(self.res_alsuitecount.get())
        Input['ALdaily'] = float(self.res_alhours.get())
        Input['Rate'] = float(self.res_suiterate.get())   
        Input['ALRate'] = float(self.res_alrate.get())       
        Input['SecRate'] = float(self.res_secrate.get())
        Input['RespRate'] = float(self.res_resprate.get())
        Input['Permocc'] = float(self.res_permocc.get())
        Input['Secocc'] = float(self.res_secocc.get())
        Input['Respocc'] = float(self.res_respocc.get())
        Input['RRSP'] = float(self.res_RRSP.get())
        Input['Vac'] = float(self.res_vac.get())
        Input['Sick'] = float(self.res_sick.get())
        Input['Stat'] = float(self.res_stat.get())
        Input['CPP'] = float(self.res_cpp.get())
        Input['EI'] = float(self.res_ei.get())
        Input['EHT'] = float(self.res_eht.get())
        Input['WSIB'] = float(self.res_wsib.get())
        Input['Health'] = float(self.res_health.get())
        Input['Dental'] = float(self.res_dental.get())
        Input['Life'] = float(self.res_life.get())
        Input['StaffMeals'] = float(self.res_staffmeals.get())
        Input['LTD'] = float(self.res_ltd.get())
        Input['Uniform'] = float(self.res_uniform.get())
        Input['HSA'] = float(self.res_hsa.get())
        Input['Addcarecost'] = float(self.res_addcarecost.get())
        Input['Rentinc'] = float(self.res_rentinc.get())
        Input['Staffinc'] = float(self.res_staffinc.get())
        Input['Otherinc'] = float(self.res_otherinc.get())
        Input['Mgmt'] = float(self.res_mgmt.get())
        LeaseUp['Years'] = int(self.res_leaseyears.get())
        LeaseUp['m1'] = float(self.res_startocc.get())
        LeaseUp['FillType'] = self.var1.get()
        Input['Startmonth'] = self.startmonth.get()
        #Skipping m1 since that was set previously
        #custom lease up

        LeaseUp['m2'] = float(self.res_m2.get())
        LeaseUp['m3'] = float(self.res_m3.get())
        LeaseUp['m4'] = float(self.res_m4.get())
        LeaseUp['m5'] = float(self.res_m5.get())
        LeaseUp['m6'] = float(self.res_m6.get())
        LeaseUp['m7'] = float(self.res_m7.get())
        LeaseUp['m8'] = float(self.res_m8.get())
        LeaseUp['m9'] = float(self.res_m9.get())
        LeaseUp['m10'] = float(self.res_m10.get())
        LeaseUp['m11'] = float(self.res_m11.get())
        LeaseUp['m12'] = float(self.res_m12.get())
        LeaseUp['m13'] = float(self.res_m13.get())
        LeaseUp['m14'] = float(self.res_m14.get())
        LeaseUp['m15'] = float(self.res_m15.get())
        LeaseUp['m16'] = float(self.res_m16.get())
        LeaseUp['m17'] = float(self.res_m17.get())
        LeaseUp['m18'] = float(self.res_m18.get())
        LeaseUp['m19'] = float(self.res_m19.get())
        LeaseUp['m20'] = float(self.res_m20.get())
        LeaseUp['m21'] = float(self.res_m21.get())
        LeaseUp['m22'] = float(self.res_m22.get())
        LeaseUp['m23'] = float(self.res_m23.get())
        LeaseUp['m24'] = float(self.res_m24.get())
        LeaseUp['m25'] = float(self.res_m25.get())
        LeaseUp['m26'] = float(self.res_m26.get())
        LeaseUp['m27'] = float(self.res_m27.get())
        LeaseUp['m28'] = float(self.res_m28.get())
        LeaseUp['m29'] = float(self.res_m29.get())
        LeaseUp['m30'] = float(self.res_m30.get())
        LeaseUp['m31'] = float(self.res_m31.get())
        LeaseUp['m32'] = float(self.res_m32.get())
        LeaseUp['m33'] = float(self.res_m33.get())
        LeaseUp['m34'] = float(self.res_m34.get())
        LeaseUp['m35'] = float(self.res_m35.get())
        LeaseUp['m36'] = float(self.res_m36.get())
        LeaseUp['m37'] = float(self.res_m25.get())
        LeaseUp['m38'] = float(self.res_m26.get())
        LeaseUp['m39'] = float(self.res_m27.get())
        LeaseUp['m40'] = float(self.res_m28.get())
        LeaseUp['m41'] = float(self.res_m29.get())
        LeaseUp['m42'] = float(self.res_m30.get())
        LeaseUp['m43'] = float(self.res_m31.get())
        LeaseUp['m44'] = float(self.res_m32.get())
        LeaseUp['m45'] = float(self.res_m33.get())
        LeaseUp['m46'] = float(self.res_m34.get())
        LeaseUp['m47'] = float(self.res_m35.get())
        LeaseUp['m48'] = float(self.res_m36.get())

        #Staffing

        Doc[0] = float(self.res_dochours.get())
        Doc[1] = float(self.res_docrate.get())

        RN[0] = float(self.res_rnhours.get())
        RN[1] = float(self.res_rnrate.get()) 

        RPN[0] = float(self.res_rpnhours.get())
        RPN[1] = float(self.res_rpnrate.get())

        PSW[0] = float(self.res_pswhours.get())
        PSW[1] = float(self.res_pswrate.get())

        UCP[0] = float(self.res_ucphours.get())
        UCP[1] = float(self.res_ucprate.get())

        ExecChef[0] = float(self.res_chefhours.get())
        ExecChef[1] = float(self.res_chefrate.get())

        Sous[0] = float(self.res_soushours.get())
        Sous[1] = float(self.res_sousrate.get())

        Cook[0] = float(self.res_cookhours.get())
        Cook[1] = float(self.res_cookrate.get())

        Server[0] = float(self.res_serverhours.get())
        Server[1] = float(self.res_serverrate.get())

        Dietaide[0] = float(self.res_dietaidehours.get())
        Dietaide[1] = float(self.res_dietaiderate.get())

        Prepcook[0] = float(self.res_prepcookhours.get())
        Prepcook[1] = float(self.res_prepcookrate.get())

        Breakcook[0] = float(self.res_breakcookhours.get())
        Breakcook[1] = float(self.res_breakcookrate.get())

        Maitred[0] = float(self.res_maitredhours.get())
        Maitred[1] = float(self.res_maitredrate.get())

        Dishwasher[0] = float(self.res_dishwasherhours.get())
        Dishwasher[1] = float(self.res_dishwasherrate.get())

        Housekeeper[0] = float(self.res_housekeeperhours.get())
        Housekeeper[1] = float(self.res_housekeeperrate.get())

        Laundry[0] = float(self.res_laundryhours.get())
        Laundry[1] = float(self.res_laundryrate.get())

        Maintmanager[0] = float(self.res_maintmanagerhours.get())
        Maintmanager[1] = float(self.res_maintmanagerrate.get())

        Maintassist[0] = float(self.res_maintassisthours.get())
        Maintassist[1] = float(self.res_maintassistrate.get())

        Lifestylemanager[0] = float(self.res_lifestylemanagerhours.get())
        Lifestylemanager[1] = float(self.res_lifestylemanagerrate.get())

        Lifestyleassist[0] = float(self.res_lifestyleassisthours.get())
        Lifestyleassist[1] = float(self.res_lifestyleassistrate.get())

        Rectherapist[0] = float(self.res_rectherapisthours.get())
        Rectherapist[1] = float(self.res_rectherapistrate.get())

        Driver[0] = float(self.res_driverhours.get())
        Driver[1] = float(self.res_driverrate.get())

        Marketer[0] = float(self.res_marketerhours.get())
        Marketer[1] = float(self.res_marketerrate.get())

        ED[0] = float(self.res_edhours.get())
        ED[1] = float(self.res_edrate.get())

        Officemanager[0] = float(self.res_officehours.get())
        Officemanager[1] = float(self.res_officerate.get())

        Concierge[0] = float(self.res_conciergehours.get())
        Concierge[1] = float(self.res_conciergerate.get())


        #PRD

        PRD['Addcare'] = float(self.res_addcare.get())
        PRD['Otherincome'] = float(self.res_otherincome.get())
        PRD['Nursing'] = float(self.res_nursing.get())
        PRD['Foodcost'] = float(self.res_foodcost.get())
        PRD['Foodother'] = float(self.res_foodother.get())
        PRD['Housekeeping'] = float(self.res_housekeeping.get())
        PRD['Lifestyles'] = float(self.res_lifestyles.get())
        PRD['Maintenance'] = float(self.res_maintenance.get())
        PRD['Admin'] = float(self.res_admin.get())
        PRD['Marketing'] = float(self.res_marketing.get())
        PRD['Utility'] = float(self.res_utility.get())
        PRD['Proptax'] = float(self.res_proptax.get())

        #Benefits Recalc

        Input['Benefits'] = float(Input['Vac'])+float(Input['Sick'])+float(Input['CPP'])+float(Input['EI'])+float(Input['EHT'])+float(Input['WSIB'])+float(Input['Health'])+float(Input['Dental'])+float(Input['Life'])+float(Input['StaffMeals'])+float(Input['LTD'])+float(Input['Uniform'])+float(Input['HSA'])




        PRD['Addcare'] = round(PRD['Addcare'] / (1+Input['Otherinc']), 5)
        PRD['Otherincome'] = round(PRD['Otherincome'] / (1+Input['Otherinc']), 5)
        PRD['Nursing'] = round(PRD['Nursing'] / (1+Input['Otherinc']), 5)
        PRD['Foodcost'] = round(PRD['Foodcost'] / (1+Input['Otherinc']), 5)
        PRD['Foodother'] = round(PRD['Foodother'] / (1+Input['Otherinc']), 5)
        PRD['Housekeeping'] = round(PRD['Housekeeping'] / (1+Input['Otherinc']), 5)
        PRD['Lifestyles'] = round(PRD['Lifestyles'] / (1+Input['Otherinc']), 5)
        PRD['Maintenance'] = round(PRD['Maintenance'] / (1+Input['Otherinc']), 5)
        PRD['Admin'] = round(PRD['Admin'] / (1+Input['Otherinc']), 5)
        PRD['Marketing'] = round(PRD['Marketing'] / (1+Input['Otherinc']), 5)
        PRD['Utility'] = round(PRD['Utility'] / (1+Input['Otherinc']), 5)
        PRD['Proptax'] = round(PRD['Proptax'] / (1+Input['Otherinc']), 5)


        Doc[1] = round(Doc[1] / (1+Input['Staffinc']), 5)
        RN[1] = round(RN[1] / (1+Input['Staffinc']), 5) 
        RPN[1] = round(RPN[1] / (1+Input['Staffinc']), 5)
        PSW[1] = round(PSW[1] / (1+Input['Staffinc']), 5)
        UCP[1] = round(UCP[1] / (1+Input['Staffinc']), 5)
        ExecChef[1] = round(ExecChef[1] / (1+Input['Staffinc']), 5)
        Sous[1] = round(Sous[1] / (1+Input['Staffinc']), 5)
        Cook[1] = round(Cook[1] / (1+Input['Staffinc']), 5)
        Server[1] = round(Server[1] / (1+Input['Staffinc']), 5)
        Dietaide[1] = round(Dietaide[1] / (1+Input['Staffinc']), 5) 
        Prepcook[1] = round(Prepcook[1] / (1+Input['Staffinc']), 5)
        Breakcook[1] = round(Breakcook[1] / (1+Input['Staffinc']), 5)
        Maitred[1] = round(Maitred[1] / (1+Input['Staffinc']), 5)
        Dishwasher[1] = round(Dishwasher[1] / (1+Input['Staffinc']), 5)
        Housekeeper[1] = round(Housekeeper[1] / (1+Input['Staffinc']), 5) 
        Laundry[1] = round(Laundry[1] / (1+Input['Staffinc']), 5)
        Maintmanager[1] = round(Maintmanager[1] / (1+Input['Staffinc']), 5)
        Maintassist[1] = round(Maintassist[1] / (1+Input['Staffinc']), 5)
        Lifestylemanager[1] = round(Lifestylemanager[1] / (1+Input['Staffinc']), 5)              
        Lifestyleassist[1] = round(Lifestyleassist[1] / (1+Input['Staffinc']), 5)
        Rectherapist[1] = round(Rectherapist[1] / (1+Input['Staffinc']), 5)             
        Driver[1] = round(Driver[1] / (1+Input['Staffinc']), 5)
        Marketer[1] = round(Marketer[1] / (1+Input['Staffinc']), 5)
        ED[1] = round(ED[1] / (1+Input['Staffinc']), 5)
        Officemanager[1] = round(Officemanager[1] / (1+Input['Staffinc']), 5) 
        Concierge[1] = round(Concierge[1] / (1+Input['Staffinc']), 5)

        Input['Rate'] = round(Input['Rate'] / (1+Input['Rentinc']), 5)
        Input['ALRate'] = round(Input['ALRate'] / (1+Input['Rentinc']), 5)
        Input['SecRate'] = round(Input['SecRate'] / (1+Input['Rentinc']), 5)
        Input['RespRate'] = round(Input['RespRate'] / (1+Input['Rentinc']), 5) 


        Input['Year'] = Input['Year'] - 1

        self.addc.set(PRD['Addcare'])
        self.otherincome.set(PRD['Otherincome'])
        self.nursing.set(PRD['Nursing'])
        self.foodcost.set(PRD['Foodcost'])
        self.foodother.set(PRD['Foodother'])
        self.housekeeping.set(PRD['Housekeeping'])
        self.lifestyles.set(PRD['Lifestyles'])
        self.maintenance.set(PRD['Maintenance'])
        self.admin.set(PRD['Admin'])
        self.marketing.set(PRD['Marketing'])
        self.utility.set(PRD['Utility'])
        self.proptax.set(PRD['Proptax'])        

        self.var3.set(Input['Year'])

        self.rate.set(Input['Rate'])
        self.alrate.set(Input['ALRate'])
        self.secrate.set(Input['SecRate'])
        self.resprate.set(Input['RespRate'])

        self.docrate.set(Doc[1])
        self.rnrate.set(RN[1])
        self.rpnrate.set(RPN[1])
        self.pswrate.set(PSW[1])
        self.ucprate.set(UCP[1])
        self.chefrate.set(ExecChef[1])
        self.sousrate.set(Sous[1])
        self.cookrate.set(Cook[1])
        self.serverrate.set(Server[1])
        self.dietaiderate.set(Dietaide[1])
        self.prepcookrate.set(Prepcook[1])
        self.breakcookrate.set(Breakcook[1])
        self.maitredrate.set(Maitred[1])
        self.dishwasherrate.set(Dishwasher[1])
        self.housekeeperrate.set(Housekeeper[1])
        self.laundryrate.set(Laundry[1])
        self.maintmanagerrate.set(Maintmanager[1])
        self.maintassistrate.set(Maintassist[1])
        self.lifestylemanagerrate.set(Lifestylemanager[1])
        self.lifestyleassistrate.set(Lifestyleassist[1])
        self.rectherapistrate.set(Rectherapist[1])
        self.driverrate.set(Driver[1])
        self.marketerrate.set(Marketer[1])
        self.edrate.set(ED[1])
        self.officerate.set(Officemanager[1])
        self.conciergerate.set(Concierge[1])



        self.update()




        with open('objs.pickle', 'wb') as f:  # Python 3: open(..., 'wb')
            pickle.dump([PRD, Input, LeaseUp, Doc, RN, RPN, PSW, UCP, ExecChef, Sous, Cook, Server, Dietaide, Prepcook, Breakcook, Maitred, Dishwasher, Housekeeper, Laundry, Maintmanager, Maintassist, Lifestylemanager, Lifestyleassist, Rectherapist, Driver, Marketer, ED, Officemanager, Concierge], f)



root = tk.Tk()
app = Application(master=root)
app.mainloop()



