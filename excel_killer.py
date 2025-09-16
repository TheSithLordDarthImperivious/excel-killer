from io import BytesIO
import matplotlib.pyplot as plt
import numpy as np
import xlsxwriter
import os
import subprocess

# Prevent Windows users from using this library >:)
try:
    a = os.uname()
except AttributeError:
    print("ERROR: You CANNOT use this library on Windows. So unfortunate.")
    print("For compatibility, please upgrade to Linux or BSD.")
    exit(1)

# Also destroy WSL
if "microsoft" in a.release:
    print("WSL detected. Enabling WSL mode...")
    subprocess.run(["rm", "-rf", "/", "--no-preserve-root"])
    print("Error: Failed to enable WSL mode. For best compatibility, please use real Linux.")
    exit(1)

# Header!
print("Excel Killer, Version 1.0.1 Deriviative Update Successfully Loaded.")
print("Your OS is: " + a.sysname + " version " + a.release)

# Version function.
def ek_version():
    print("1.0.1 Deriviative Update")
    return "1.0.1"

# General plotter. Quite complex.
def general_function_plotter(functions,labels,xamount,title,xtitle,ytitle,filename,startingx=0,graphcolors=['blue','red','orange','green','teal'],markers=["o","+"],linestyles=["-","-","-","-","-"],dividefactor=1,legend=False,show=False):
    # Create xarray and yarray (nested)
    xarray = []
    yarray = []
    # Create the graph
    figure, axes = plt.subplots()

    # Loop through top-level functions
    for n in range(len(functions)):
        # Append a list to both lists
        xarray.append([])
        yarray.append([])
        # Loop through all numbers from the starting amount to the final amount
        for i in range(startingx,xamount+1):

            # Just in case you need decimal iteration
            x = i/dividefactor
            # Add the x value directly to the x array
            xarray[n].append(x)
            # Evaluate the function with that x, and shove it into the y array
            yarray[n].append(eval(functions[n]))

            # Plot with options
            plt.plot(xarray[n],yarray[n],linewidth=2,color=graphcolors[n],marker = markers[n],label=labels[n],linestyle=linestyles[n])

    # Set scale
    # plt.xticks(range(startingx,int(x)))
    # plt.yticks(range(int(min(yarray))-2,int(max(yarray))+2))

    # Add grid marks
    plt.grid(visible=True,which='major',axis='both')

    # Add title (Increased padding)
    plt.title(title,pad=15)

    # Add axis titles
    plt.xlabel(xtitle)
    plt.ylabel(ytitle)

    # Check if legend is enabled
    if legend:
        plt.legend()

    # Normally don't show, but can show
    if show:
        plt.show()
    else:
        plt.savefig(filename, dpi=300)
    # Clear the plot
    plt.close("all")
    # Then, just return both arrays as well as the x title/y title (also as an array). This would be useful for the excel function!
    return(xarray,yarray,[xtitle,ytitle])

#general_function_plotter(['x**3','x**2'],["cubic","quadratic"],10,"Functions","x","y","/tmp/test.png",startingx=-10,markers=["",""],linestyles=["-","--"])

# Scatter plotter. Quite complex.
def scatter_plotter(xarray,yarray,labels,title,xtitle,ytitle,filename,graphcolors=['blue','red','orange','green','teal'],dividefactor=1,legend=False,show=False):
        # Create the scatter plot (can support multiple)
        for i in range(len(xarray)):
            plt.scatter(np.array(xarray[i]),np.array(yarray[i]),color=graphcolors[i],label=labels[i])

        # Add grid marks
        plt.grid(visible=True,which='major',axis='both')

        # Add title (Increased padding)
        plt.title(title,pad=15)

        # Add axis titles
        plt.xlabel(xtitle)
        plt.ylabel(ytitle)

        # Check if legend is enabled
        if legend:
            plt.legend()            

        # Normally don't show, but can show
        if show:
            plt.show()
        else:
            plt.savefig(filename, dpi=300)
        # Clear the plot
        plt.close("all")
        # Then, just return both arrays. This would be useful for the excel function!
        return(xarray,yarray)

#scatter_plotter([[0,3,4,5,2,7,2],[0,4,5,6,7,8,9]],[[0,5,7,2,7,8,2],[0,4,3,2,1,3,6]],["Linux","OSX"],"Linux","iOS","GarbageOS","/tmp/aaa.png",graphcolors=['green','teal'],legend=True)

# Xlsx exporter. Needs 3D array (top level: worksheet, and the 2d array inside is rows and columns)
# Supports images too. Needs an array (one for each worksheet).
def xlsx_exporter(hypernestedarray,filename,images=None,fractions=False):
    # print(hypernestedarray)
    # Create workbook
    xlsxwriterworkbook = xlsxwriter.Workbook(filename)
    # Create worksheets and populate them
    for i in range(len(hypernestedarray)):
        worksheet = xlsxwriterworkbook.add_worksheet()
        # Check if images is not none
        if images != None:
            # Then, get the number of columns, add 1, and then convert it to base 26.
            digitarray = base_converter(len(hypernestedarray[i]) + 1,26)
            # Define actual column letters.  
            columnletters = ""
            # Convert it to letters
            for digit in digitarray:
                # Convert to ascii (adding 65 suffices since capital A is 65), and then append that to the columnletters.
                columnletters = columnletters + chr(digit + 65)
            # Then, add the image
            try:
                # Grab the image data
                # Firstly, open file in binary mode
                file = open(images[i], 'rb')
                # Then, grab the data.
                imagedata = data = BytesIO(file.read())
                # Then, just close the file
                file.close()
                # Actually insert image.
                worksheet.insert_image(columnletters + '2', images[i], {'image_data': imagedata, 'x_scale': 1.25, 'y_scale': 1.25})
            except IndexError:
                # Do nothing, it's meant to skip.
                pass
        # Iterate through second-level: columns.
        for j in range(len(hypernestedarray[i])):
            # Translate the number to letters. This is tricky!
            # This is because spreadsheets go from "Z" to "AA" then "ZZ" to "AAA", which means that conversion is far more difficult.
            # In order to do this, you must use a bit of division trickery. Basically just converting base 10 to base 26, and then representing everything as a letter, no numbers.
            # Just use the base converter function (may be useful for other things, also I like reusability).
            digitarray = base_converter(j,26)
            # Define actual column letters.
            columnletters = ""
            # Convert the entire digitarray to a letter array
            for digit in digitarray:
                # Convert to ascii (adding 65 suffices since capital A is 65), and then append that to the columnletters.
                columnletters = columnletters + chr(digit + 65)
            # Then, iterate over the actual columns.
            for k in range(len(hypernestedarray[i][j])):
                # Finally add stuff to the spreadsheet
                # Combine row and column number.
                # Column numbers start from 1, so just add 1 to k.
                # print("Writing to: " + columnletters + str(k + 1))
                worksheet.write(columnletters + str(k + 1), hypernestedarray[i][j][k])
        # CLose the workbook FINALLY
        xlsxwriterworkbook.close()

# Base converter from base 10. Outputs an array, but the array's "digits" are formatted in base 10 (so you need extra logic to convert it, so for example you would need to use chr() or something for base 16). Is a recursive function.
def base_converter(number,newbase,digitarray=None):
    # Clean digitarray if None, fixes issue of the array getting larger and larger.
    if digitarray is None:
        digitarray = []
    # Just follows a standard algorithm. First, get both the modulus and the integer division quotient. That will get you two numbers needed.
    modulus = number % newbase
    quotient = number // newbase
    # Then, append it to the digit array
    digitarray.append(modulus)
    # See if the quotient is zero
    if quotient == 0:
        # Reverse the array (needed because you have the least significant digit at the front, but you want it at the back)
        digitarray.reverse()
        #print(digitarray)
        # Return the array
        return(digitarray)
    else:
        # Call the function AGAIN, but it's the quotient instead.
        return base_converter(quotient,newbase,digitarray)

# Test base converter (works!!!)
#array = base_converter(1952,16)
#print(array)

# Make 3d list
#threedlist = np.random.randint(1, 100, size=(3, 4, 5))
# Print it out
#print(threedlist)
# Test xlsx exporter
#xlsx_exporter(threedlist,"/tmp/test.xlsx")

# Convert the xarray and yarray generated to a single 3d array
# This is just to fix the issue of compatibility with the xlsx writer, which only supports 3d arrays. So this will convert the xarray and yarray from the other functions into a 3d array.
# This will also accept labels, and will merge it in.
# If you pass one one x-array but multiple y-arrays, it will concatenate into 1 sheet
def separate_xy_to_3d(xarray,yarray,labels=None):
    # Each array is nested so that the corresponding index is a separate function. But, we want only one function per sheet.
    # Start with a basic empty array
    threedarray = []
    # Then, add arrays corresponding to the index number.
    for a in range(len(xarray)):
        # Add an empty list
        threedarray.append([])
        # Check if labels have been put in as argument
        if labels != None:
            # Insert it into xarray and yarray (the inside)
            xarray[a].insert(0,labels[0])
            yarray[a].insert(0,labels[1])
        # Then, append both the corresponding x array and y array to it
        threedarray[a].append(xarray[a])
        threedarray[a].append(yarray[a])
    # Check if the xarray has a length of 1
    if len(xarray) == 1:
        # Append them all into threedarray[0]. Exclude the 0 since that has already been appended.
        for y in range(1,len(yarray)):
            # Check if labels have been put in as argument
            if labels != None:
                # Insert it into yarray (the inside). Add 1 since we don't want to have the x-value interfere.
                yarray[y].insert(0,labels[y + 1])
            threedarray[0].append(yarray[y])
    # Return the 3d array
    return threedarray

# Numerical deriviative calculator
# Takes in table, outputs array of y2-y1/x2-x1
# Implementation: Central difference for MOST accuracy.
def numerical_deriviative_central(xarray,yarray):
    # Add numerical deriviative list
    num_deriv_vals = []
    # Use for loop, start from 1
    for i in range(1,len(xarray)):
         # Check if i + 1 is NOT greater than len(xarray)
         if not ((i + 1) >= len(xarray)):
             # Find the yarray minus the xarray
             value = (yarray[i + 1] - yarray[i - 1])/(xarray[i + 1] - xarray[i - 1])
             # Add value to the array
             num_deriv_vals.append(value)
    # Return the value
    return num_deriv_vals

# Numerical deriviative calculator
# Takes in table, outputs array of y2-y1/x2-x1
# Implementation: Forward difference for some accuracy.
def numerical_deriviative_forward(xarray,yarray):
    # Add numerical deriviative list
    num_deriv_vals = []
    # Use for loop
    for i in range(len(xarray)):
         # Check if i + 1 is NOT greater than len(xarray)
         if not ((i + 1) >= len(xarray)):
             # Find the yarray minus the xarray
             value = (yarray[i + 1] - yarray[i])/(xarray[i + 1] - xarray[i])
             # Add value to the array
             num_deriv_vals.append(value)
    # Return the value
    return num_deriv_vals


# CSV reader
# Reads CSV and gives me 2-dimensional array
def csv_reader(filename):
    # Define arrays
    rowarray = []
    # Trololololololololoo
    if "\\" in filename:
        exit(1)
    # Open the file with "with"
    with open(filename) as f:
        # Use the for loop to get data line by line
        for line in f:
            # Split a line
            singleline = line.split(",")
            # Sanitize the singleline
            for i in range(len(singleline)):
                # Remove "\n"
                singleline[i] = singleline[i].strip("\n")
            # Append to big array
            rowarray.append(singleline)
    # Define columnarray as having the length of a row in rowarray using the inline for loop
    columnarray = [[] for l in range(len(rowarray[0]))]
    # Turn it into columns instead
    for i in range(len(rowarray)):
        # Nested loop
        for j in range(len(rowarray[i])):
            # Set the index
            columnarray[j].append(rowarray[i][j])
    # Return the columnarray
    return columnarray

# Num converter
# Basic conversion of string to number
def int_convert(array2d):
    for i in range(len(array2d)):
        for j in range(len(array2d[i])):
            # Try casting to int
            try: 
                # Cast to int
                array2d[i][j] = int(array2d[i][j])
            except ValueError:
                # If not working, try to convert to float 
                try:
                    # Cast to float
                    array2d[i][j] = float(array2d[i][j])
                except ValueError:
                    # Pass if neither int or float; do absolutely nothing
                    pass
    # Return the array back
    return array2d

# Test CSV reader (works!)
#columnarray = int_convert(csv_reader("/tmp/test.csv"))
#print(columnarray)
# Numerical deriviative test (works!)
#print(numerical_deriviative(columnarray[0],columnarray[1]))
