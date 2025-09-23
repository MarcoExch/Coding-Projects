# AHPA #10 - What's The Temperature? _ Marco Echevarria

# Create a program that will allow a 
# user to tell what type of 
# temperature they will be entering 
# (F/C), then enter a temperature 
# that the facility can be set to, 
# and then convert that temperature 
# - to either Celsius or Fahrenheit.
#
# Student Name: Marco Echevarria
#


# When writing a function, you need to pick a name for the function. 
# Define a variable for each argument. 
# The function will perform a task using the arguments.

# CREATING THE BODY OF THE FUNCTION



# TO GET THE RESULT OF THE FUNCTION, YOU NEED TO USE THE RETURN STATEMENT
# 1. My first function will ask the user if we are working with Fahrenheit or Celsius!
def selectTemp():
    print("Entering") 
    unitSelection = input("Which unit of temperature will you be entering? Enter F for Fahrenheit or C for Celsius: ") # this line will ask the user to input either F or C and will store that value in the variable unitSelection.
    print("You selected: {}".format(unitSelection)) # this will print the value of unitSelection that the user entered using the input() function and .format() method.
    return unitSelection # this is the return statement for function 1. It will return the value of unitSelection to the variable that called the function.


# 2. This function will only run if the first function returned "F" or "f". This function will then ask the user if they would like to convert the temperature to Celsius.
def enter_Fahrenheit_temp():
    print("You selected Fahrenheit!")
    temp_F = float(input("Please enter the temperature in Fahrenheit: ")) # this line will ask the user to input the temperature in Fahrenheit and will store that value in the variable temp_F. I used float() to convert the input string to a floating point number.
    print("You entered: {} degrees Fahrenheit".format(temp_F)) # this will print the value of temp_F that the user entered using the input() function and .format() method.. 
    F_to_C_Calc = input("Would you like to convert that to Celsius? (Y/N)")
    if F_to_C_Calc == "Y" or F_to_C_Calc == "y":
        temp_C = (temp_F - 32) * 1.8
        print("You selected Yes.")
        print("The temperature in Celsius is: {} degrees".format(temp_C))
        print("Have an amazing day!")   
    elif F_to_C_Calc == "N" or F_to_C_Calc == "n":
        print("You selected not to convert the temperature.")
        print("Have an amazing day!")
    else:
        print("Invalid selection. Please enter Y for Yes or N for No.")
    return temp_F # this is the return statement for function 2. It will return the value of temp_F to the variable that called the function.


# 3. This function will only run if the first function returned "C" or "c". This function will then ask the user if they would like to convert the temperature to Fahrenheit.
def enter_Celsius_temp():
    print("You selected Celsius!")
    temp_C = float(input("Please enter the temperature in Celsius: "))
    print("You entered: {} degrees Celsius".format(temp_C))
    C_to_F_Calc = input("Would you like to convert that to Fahrenheit? (Y/N)")
    if C_to_F_Calc == "Y" or C_to_F_Calc == "y":
        temp_F = (temp_C * 1.8) + 32
        print("You selected Yes.")
        print("The temperature in Fahrenheit is: {} degrees".format(temp_F))
        print("Have an amazing day!")   
    elif C_to_F_Calc == "N" or C_to_F_Calc == "n":
        print("You selected not to convert the temperature.")
        print("Have an amazing day!")
    else:
        print("Invalid selection. Please enter Y for Yes or N for No.")
    return temp_C # this is the return statement for function 3. It will return the value of temp_C to the variable that called the function.

 
# ask user for unit of measurement
# 1. First function will ask the user to select the unit of measurementment. 
unitSelection = selectTemp() # this is the call to the function number 1. 
# 2. Depending on the return value of the first function, we will call either function 2 or function 3. I used an if and elif statement to do this.
if unitSelection == "F" or unitSelection == "f": # if the return value is equal to F or f, the the function assigned to enter_Fahrenheit_temp() will be called and will run!
    # Call this function if user selected Fahrenheit
    enter_Fahrenheit_temp() # call to function 2
elif unitSelection == "C" or unitSelection == "c": # if the return value is equal to C or c, the the function assigned to enter_Celsius_temp() will be called and will run!
    # Call this function if user selected Celsius
    enter_Celsius_temp() # call to function 3 
else:
    print("Invalid selection. Please enter F for Fahrenheit or C for Celsius.") # if the return value is anything other than F, f, C, or c, this message will print and the program will end. 


# Python is an interpreted language, which means that it runs line by line. This means that it needs to see a function before I can call it.
# This is why we define the functions at the top of the program, and then call them at the bottom of the program.
