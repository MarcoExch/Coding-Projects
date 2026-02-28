# AHPA #20 - State Weed Info
#
# Open the state data file and create 3
# separate dictionaries: one for 
# population, one for 
# representatives, and one for  % of 
# U.S. population.
#
# Answer the following questions:
# What % of the U.S. lives in the 
#original 13 colonies?
# [New Hampshire, Massachusetts, 
# Connecticut, Rhode Island, New York, 
# New Jersey, Pennsylvania, Delaware, 
# Maryland, Virginia, North Carolina, 
# South Carolina, Georgia]
#
# If California fell into the ocean, 
# what % of our population would we 
# lose?
# 
# If President Biden needs to get a 
# bill passed and only California, 
# Texas, Florida, and New York support 
# it, will it pass in the House? 
# [There are 435 representatives]
#
# What percentage of representatives 
# come from Florida?
# 
# Four states have legalized marijuana 
# for recreational use (Washington , 
# Oregon , Colorado, and Alaska). How 
# many people can legally use weed?
#

infile = open("AHPA #20 - State Data.txt", "r")

population = {} # this is a dictionary to hold the population data
representatives = {} # this is a dictionary to hold the representatives data

for line in infile: # this loop reads each line of the file and processes it. it will iterate through each line, split it into parts, and store the population and representatives in the respective dictionaries using the state name as the key.
    parts = line.strip().split("\t") # because the data is tab-separated, we split the line on tabs to get the state name, population, and representatives as separate parts
    state = parts[0] # this line will store the state name in the variable 'state' for use as a key in the dictionaries
    population[state] = int(parts[1]) # store population in the dictionary. int is used to convert the population from a string to an integer for numerical calculations later on
    representatives[state] = int(parts[2]) # store representatives in the dictionary.  

infile.close()

us_population = sum(population.values()) # this will store the total population of the US by summing all the values in the population dictionary. this is necessary for calculating percentages later on.

# Calculate percent population from the data
percent_population = {} # this is a dictionary to hold the percentage of the US population for each state. we will calculate this by dividing each state's population by the total US population and multiplying by 100 to get a percentage.
for state in population: # this for loop iterates through each state in the population dictionary to calculate its percentage of the total US population. it uses the state name as a key to access the population value and then performs the calculation.
    percent_population[state] = (population[state] / us_population) * 100 # this line calculates the percentage of the US population for each state and stores it in the percent_population dictionary using the same state name as a key.

original_13_colonies = {"New Hampshire", "Massachusetts",
"Connecticut", "Rhode Island", "New York",
"New Jersey", "Pennsylvania", "Delaware",
"Maryland", "Virginia", "North Carolina",
"South Carolina", "Georgia"} # this set I made will help us easily check which states are part of the original 13 colonies when we calculate the percentage of the US population that lives in those states.

print ("______________________________________________________________________________________________")
print("1. % of U.S. living in the original 13 colonies:")
colony_pct = sum(percent_population[s] for s in original_13_colonies)
print(f"   {colony_pct:.2f}%")
print ("______________________________________________________________________________________________")

print ("______________________________________________________________________________________________")
print("2. % of U.S. population lost if California fell into the ocean:")
print(f"   {percent_population['California']:.2f}%")
print ("______________________________________________________________________________________________")



print ("______________________________________________________________________________________________")
print("3. Will the bill pass with only CA, TX, FL, and NY?")
supporting_reps = sum(representatives[s] for s in ["California", "Texas", "Florida", "New York"]) # s in this line means we are iterating through the list of states that support the bill (California, Texas, Florida, and New York) and summing their representatives to get the total number of supporting representatives. this will be used to determine if the bill will pass in the House, which requires a majority of 435 representatives.
majority_needed = 435 // 2 + 1 # this line will calculate the majority needed to pass a bill in the House of Representatives. since there are 435 representatives, we divide by 2 to get half and then add 1 to get the minimum number of representatives needed for a majority.
print(f"   Supporting reps: {supporting_reps}, Majority needed: {majority_needed}") # this line will print out the number of supporting representatives and the majority needed for clarity before stating whether the bill will pass or not.
print(f"   {'Yes, it will pass!' if supporting_reps >= majority_needed else 'No, it will not pass.'}")
print ("______________________________________________________________________________________________")


print ("______________________________________________________________________________________________")
print("4. % of representatives from Florida:")
fl_pct = (representatives["Florida"] / 435) * 100 # this line calculates the percentage of representatives from Florida by dividing the number of representatives from Florida by the total number of representatives (435) and multiplying by 100 to get a percentage.
print(f"   {fl_pct:.2f}%")
print ("______________________________________________________________________________________________")


print ("______________________________________________________________________________________________")
print("5. Population that can legally use marijuana (WA, OR, CO, AK):")
weed_pop = sum(population[s] for s in ["Washington", "Oregon", "Colorado", "Alaska"]) # this line calculates the total population that can legally use marijuana by summing the populations of the states where it is legal (Washington, Oregon, Colorado, and Alaska).
print(f"   {weed_pop:,}") 
print ("______________________________________________________________________________________________")