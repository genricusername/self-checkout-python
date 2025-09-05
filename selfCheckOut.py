import re
import openpyxl
import os
import time

items = []
itemAmounts=[]
cardNum = " "
ccv = " "
expDate = " "
firstName = " "
lastName = " "
#start on row 2 to not interfere with title's telling you what row contains what
Row = 2
#validate the credit card "exist"
def validateFilePath(cardFile):
    return os.path.isfile(cardFile)

def shop(items, itemAmounts):
    #find out how many items theyre buying, and what they with and how many of each
    amount = input("how many  individual items have you bought today? ")
    #make sure they enter a number than convert it to an int
    while not amount.isdigit():
        amount = input("please input the *number* of individual items you have: ")
    amount = int(amount)
    #based off the amount of items they have loop through and ask them to "scan" each item and how many of those tiems you have 
    for x in range(amount):
        #y is here so instead of saying 0 item itll say 1
        y = x + 1
        item = input(f"what is the {y} item youre buying ")
        itemAmount = input(f"how many of {item} did you buy? ")
        #add items to list
        items.append(item)
        itemAmounts.append(itemAmount)
    #give user time to grab card
    print("get your card ready...")
    time.sleep(5)
    return items, itemAmounts                      

def cardCheck():
    #check for 16 digits or 4 digits and a space or - for credit card numbers
    cardPattern = r'^\d{16}$|^\d{4}[- ]\d{4}[- ]\d{4}[- ]\d{4}$'
    #find 3 numbers on the back
    ccvPattern = r'^\d{3}$'
    #find the expiry date look for 2 digits a seperating \ than another 2 digits
    expDatePattern = r'^\d{2}[/]\d{2}$'
    #look for characters or characters with a - or ' between another set of characters
    namePattern = r'[A-Za-z]$|^[A-Za-z][-\'][A-Za-z]$'
    #switch for which name gets found first
    whichName = "first"
    global cardNum
    global ccv
    global expDate
    global firstName
    global lastName
    
    #get the users "card" and verify its numbers using above regex
    #if the card file has quotes remove them so itll safely pass through the validator 
    cardFile = input("insert card here: ")
    if(cardFile[0] == '"' and cardFile[-1] == '"'):
        cardFile = cardFile[1:-1]
    if validateFilePath(cardFile):
        cardPath = open(cardFile, 'r')
        cardContent = cardPath.read()
        cardList = cardContent.split()
        cardPath.close()
    else:
        #while the card isnt valid loop through until they get a valid card
        while not validateFilePath(cardFile):
            print("card invalid")
            cardFile = input("please insert another card or try again: ")

#loop through the list until the card details are saved
    for x in range(len(cardList)):
        if re.search(cardPattern, cardList[x]):
            cardNum = cardList[x]
            continue
        elif re.search(ccvPattern, cardList[x]):
            ccv = cardList[x]
            continue
        elif re.search(expDatePattern, cardList[x]):
            expDate = cardList[x]
            continue
        elif re.search(namePattern,cardList[x]):
        #find first name first than last before resetting it so it can find another name
            if (whichName == "first"):
                firstName = cardList[x]
                whichName = "last"
                continue
            elif(whichName == "last"):
                lastName = cardList[x]
                whichName = "first"
                continue
    
    return cardNum, ccv, expDate, firstName, lastName


def spreadSheet(cardNum, ccv, expDate, firstName, lastName, items, itemAmounts):
    try:
        wb = openpyxl.load_workbook(r".StoreSpread.xlsx")
        sheet = wb['Sheet1']
    except FileNotFoundError:
        #create workbook if its not there
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Sheet1"
        #assign the proper row titles and values as well as default stock amounts
        sheet.cell(row=1, column=1, value="NAME")
        sheet.cell(row=1, column=2, value="CARDNUM")
        sheet.cell(row=1, column=3, value="CCV")
        sheet.cell(row=1, column=4, value="EXPDATE")
        sheet.cell(row=1, column=5, value="ITEM(S)")
        sheet.cell(row=1, column=6, value="AMOUNTS")
        sheet.cell(row=1, column=7, value="TIME")
        sheet.cell(row=1, column=9, value="ITEMS")
        sheet.cell(row=1, column=10, value="AMOUNTS")
        sheet.cell(row=2, column=9, value="apples")
        sheet.cell(row=3, column=9, value="candles")
        sheet.cell(row=4, column=9, value="shoes")
        sheet.cell(row=5, column=9, value="cards")
        sheet.cell(row=6, column=9, value="banana")
        sheet.cell(row=7, column=9, value="beef")
        sheet.cell(row=8, column=9, value="chicken")
        sheet.cell(row=9, column=9, value="chips")
        sheet.cell(row=10, column=9, value="honey")
        sheet.cell(row=11, column=9, value="pens")
        sheet.cell(row=2, column=10, value="100")
        sheet.cell(row=3, column=10, value="50")
        sheet.cell(row=4, column=10, value="20")
        sheet.cell(row=5, column=10, value="30")
        sheet.cell(row=6, column=10, value="35")
        sheet.cell(row=7, column=10, value="50")
        sheet.cell(row=8, column=10, value="50")
        sheet.cell(row=9, column=10, value="100")
        sheet.cell(row=10, column=10, value="50")
        sheet.cell(row=11, column=10, value="45")
        
    global Row
    #record the time it was bought
    now = time.time()
    timeBought = time.ctime(now)
    #combine the names to get their full name before putting it in the spreadsheet
    fullName = firstName + " " + lastName + "."
    #join the items and make it so their split with a , eg. apples, pears, milk, etc
    itemList = ", ".join(items)
    amountList =", ".join(itemAmounts)

    #look through their list and remove the items they bought from the stock
    for x in range(len(items)):
        if (items[x] == "apple" or items[x] == "apples"):
            stock = sheet.cell(row=2, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=2,column=10,value=stock)
        if (items[x] == "candles" or items[x] == "candle"):
            stock = sheet.cell(row=3, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=3,column=10,value=stock)
        if (items[x] == "shoes"):
            stock = sheet.cell(row=4, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=4,column=10,value=stock)
        if (items[x] == "cards"):
            stock = sheet.cell(row=5, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=5,column=10,value=stock)
        if (items[x] == "bananas" or items[x] == "banana"):
            stock = sheet.cell(row=6, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=6,column=10,value=stock)
        if (items[x] == "beef"):
            stock = sheet.cell(row=7, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=7,column=10,value=stock)
        if (items[x] == "chicken"):
            stock = sheet.cell(row=8, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=8,column=10,value=stock)
        if (items[x] == "chips"):
            stock = sheet.cell(row=9, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=9,column=10,value=stock)
        if (items[x] == "honey"):
            stock = sheet.cell(row=10, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=10,column=10,value=stock)
        if (items[x] == "pen" or items[x] == "pens"):
            stock = sheet.cell(row=11, column=10).value
            stock = int(stock)
            amountBought = itemAmounts[x]
            amountBought = int(amountBought)
            stock = stock - amountBought
            sheet.cell(row=11,column=10,value=stock)
    
    #insert the values into the spread sheet before heading to the next row so data wont overlap.
    sheet.cell(row=Row, column=1, value=fullName)
    sheet.cell(row=Row, column=2, value=cardNum)
    sheet.cell(row=Row, column=3, value=ccv)
    sheet.cell(row=Row, column=4, value=expDate)
    sheet.cell(row=Row, column=5, value=itemList)
    sheet.cell(row=Row, column=6, value=amountList)
    sheet.cell(row=Row, column=7, value=timeBought)
    wb.save(r".StoreSpread.xlsx")
    #go to next row, thank the customer for their buisness and give them time to walk away before to loops back for the next customer
    Row = Row + 1
    print("thank you for shopping :)")
    time.sleep(12)
    runAgain()


#function to contsantly let customers shop
def runAgain():
    if shop(items, itemAmounts):
        if cardCheck():
            if spreadSheet(cardNum , ccv , expDate , firstName , lastName , items , itemAmounts):
                runAgain()

#start the program
runAgain()
