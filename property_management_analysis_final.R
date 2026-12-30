# ============================================================
# PROPERTY MANAGEMENT DATA QUALITY ASSESSMENT
# Beginner-friendly R script
#
# Run one section at a time using Cmd + Enter (Mac).
# Keep this script and Property_Management.xlsx in one folder.
#
# Note about the reference PDF:
# The PDF uses two PROPERTY SALES datasets. This assignment uses
# one PROPERTY MANAGEMENT dataset, so sales-specific fields and
# the two-dataset merge are not included here.
# ============================================================


# ------------------------------------------------------------
# STEP 1: SET THE WORKING DIRECTORY
# ------------------------------------------------------------

# Check the current working directory.
getwd()

# Set the working directory.
setwd("/Users/hemanageshwaran/Desktop/Data Interpret Project")


# ------------------------------------------------------------
# STEP 2: LOAD THE EXCEL FILE
# ------------------------------------------------------------

# Install and load readxl.
install.packages("readxl")
library(readxl)

# Read the Excel file.
raw <- read_excel("/Users/hemanageshwaran/Desktop/Data Interpret Project/Property_Management.xlsx")

# Check the number of rows and columns.
dim(raw)

# View the first few rows.
head(raw)


# ------------------------------------------------------------
# STEP 3: EXPLORE THE DATA
# ------------------------------------------------------------

# Show the column names.
names(raw)

# Check the data types.
str(raw)

# View summary information.
summary(raw)

# Count missing values in each column.
colSums(is.na(raw))


# ------------------------------------------------------------
# STEP 4: CHECK FOR AND REMOVE DUPLICATE ROWS
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC1 : Test Scenario : Duplicate record detection and removal
# Verify that duplicate records are identified and removed
# without changing the original raw dataset.
# Validation rules or points :
#   - Number of duplicate rows detected = 200.
#   - Records remaining after removal = 10,500.
#   - Reconciliation holds: 10,700 - 200 = 10,500.
#   - Raw dataset is retained and not overwritten.
#   - Edge case (boundary) zero duplicates would return 0 and
#     leave the row count unchanged.
#   - Edge case (invalid data) only rows identical across every
#     column are flagged; near-duplicates are not.
# R code :
#   See the commands directly below this block.
# ------------------------------------------------------------

# Count duplicate rows.
sum(duplicated(raw))

# Remove duplicate rows.
# The original raw data is not changed.
data_no_duplicates <- raw[!duplicated(raw), ]

# Compare the number of rows.
nrow(raw)
nrow(data_no_duplicates)


# ------------------------------------------------------------
# STEP 5: CHECK DATA QUALITY ISSUES
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC3 : Test Scenario : Placeholder value detection
# Verify that the numeric placeholder -999 is detected and
# counted in each affected numerical column.
# Validation rules or points :
#   - TenantRating = 546.
#   - Age = 520.
#   - LeaseMonths = 492.
#   - MonthlyRent = 520.
#   - RentalDiscount = 524.
#   - Total placeholder occurrences = 2,602 (sum of the five
#     counts).
#   - Edge case (boundary) -999 is outside any valid range for
#     age, rent, lease length, discount and rating.
#   - Edge case (invalid data) existing NA values are ignored
#     (na.rm = TRUE) so they are not counted as placeholders.
# R code :
#   See the commands directly below this block.
# ------------------------------------------------------------

# 5A. Check placeholder values in numerical columns.
# -999 may represent values that were not recorded.

sum(raw$TenantRating == -999, na.rm = TRUE)
sum(raw$Age == -999, na.rm = TRUE)
sum(raw$LeaseMonths == -999, na.rm = TRUE)
sum(raw$MonthlyRent == -999, na.rm = TRUE)
sum(raw$RentalDiscount == -999, na.rm = TRUE)

# 5B. Remove extra spaces from selected text columns.
# This helps avoid treating "Student" and " Student " as different values.

data_no_duplicates$TenantType <-
  trimws(data_no_duplicates$TenantType)

data_no_duplicates$Region <-
  trimws(data_no_duplicates$Region)

data_no_duplicates$PropertyType <-
  trimws(data_no_duplicates$PropertyType)

data_no_duplicates$PaymentMethod <-
  trimws(data_no_duplicates$PaymentMethod)

data_no_duplicates$Gender <-
  trimws(data_no_duplicates$Gender)

# ------------------------------------------------------------
# TC4 : Test Scenario : Categorical data validation
# Verify that category frequencies are counted and that invalid
# or unexpected labels are identified.
# Validation rules or points :
#   - Every permitted category has a frequency count.
#   - Invalid labels ERROR, INVALID, UNKNOWN and XXX are visible
#     in the tables.
#   - Total invalid categorical entries across the four columns =
#     55.
#   - Missing values are displayed (useNA = "ifany") rather than
#     hidden.
#   - Edge case (invalid data) labels that differ from the
#     permitted list by spelling or case are listed as separate
#     categories.
#   - Edge case (boundary) a category with a very low frequency is
#     still displayed.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# 5C. Check the categories and their frequencies.

table(data_no_duplicates$TenantType, useNA = "ifany")
table(data_no_duplicates$Region, useNA = "ifany")
table(data_no_duplicates$PropertyType, useNA = "ifany")
table(data_no_duplicates$PaymentMethod, useNA = "ifany")
table(data_no_duplicates$Gender, useNA = "ifany")

# ------------------------------------------------------------
# TC2 : Test Scenario : Uniqueness and valid categories
# Verify that categorical columns contain only permitted values
# and that unexpected labels are identified.
# Validation rules or points :
#   - TenantType contains only Student, Professional, Senior,
#     Corporate.
#   - Region contains only E, N, W, S.
#   - PropertyType contains only House, Apartment, Office, Retail.
#   - PaymentMethod contains only Direct Debit, Bank Transfer,
#     Credit Card.
#   - Gender contains only M, F.
#   - Any other label is reported as invalid.
#   - Edge case (invalid data) labels UNKNOWN, INVALID, XXX and
#     ERROR are expected to be flagged.
#   - Edge case (boundary) a column with exactly the permitted
#     values returns no invalid label.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# 5D. Display the unique values in categorical columns.

unique(data_no_duplicates$TenantType)
unique(data_no_duplicates$Region)
unique(data_no_duplicates$PropertyType)
unique(data_no_duplicates$PaymentMethod)
unique(data_no_duplicates$Gender)

# ------------------------------------------------------------
# TC5 : Test Scenario : String length validation
# Verify that identifier and category values are checked for
# length so that values needing a format review are flagged.
# Validation rules or points :
#   - LeaseID, TenantID and PropertyID lengths are inspected.
#   - Varying lengths in the ID columns are flagged for format
#     review.
#   - TenantType and PropertyType lengths differ naturally because
#     category names differ.
#   - A value is classed as an error only after comparison with
#     the defined format.
#   - Edge case (boundary) shortest and longest values in each ID
#     column are checked.
#   - Edge case (invalid data) IDs with extra or missing
#     characters produce a different nchar() value.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# 5E. Check the length of ID and text values.
# These commands show the lengths; they do not decide whether
# an ID is valid unless the expected length is known.

nchar(as.character(data_no_duplicates$LeaseID))
nchar(as.character(data_no_duplicates$TenantID))
nchar(as.character(data_no_duplicates$PropertyID))
nchar(as.character(data_no_duplicates$TenantType))
nchar(as.character(data_no_duplicates$PropertyType))

# ------------------------------------------------------------
# TC6 : Test Scenario : Date sequence validation
# Verify that each tenant's move-in date is not earlier than the
# application date.
# Validation rules or points :
#   - MoveInDate should not be earlier than ApplicationDate.
#   - Number of violating records = 155.
#   - Records with NA dates are excluded from the count (na.rm =
#     TRUE).
#   - Edge case (boundary) MoveInDate equal to ApplicationDate is
#     valid and not counted.
#   - Edge case (invalid data) NA dates are ignored rather than
#     raising an error.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# 5F. Convert date columns to Date format before comparing them.

data_no_duplicates$ApplicationDate <-
  as.Date(data_no_duplicates$ApplicationDate)

data_no_duplicates$MoveInDate <-
  as.Date(data_no_duplicates$MoveInDate)

# Check whether a move-in date is earlier than the application date.
date_problem <- data_no_duplicates$MoveInDate <
  data_no_duplicates$ApplicationDate

sum(date_problem, na.rm = TRUE)

# ------------------------------------------------------------
# STEP 6: FORMAT THE DATA
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC7 : Test Scenario : Data type standardisation
# Verify that identifier fields are stored as character values
# and date fields use the Date format.
# Validation rules or points :
#   - Dataset contains 10,500 rows and 18 columns.
#   - LeaseID, TenantID, PropertyID and PropertyManagerID are
#     character.
#   - ApplicationDate, MoveInDate and DateOfBirth are Date.
#   - Edge case (invalid data) dates stored as text would return
#     class "character" and fail VP3.
#   - Edge case (boundary) ID values with leading zeros are
#     preserved only if stored as character.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Make a working copy for cleaning.
cleaned <- data_no_duplicates

# Convert ID columns to character.
cleaned$LeaseID <- as.character(cleaned$LeaseID)
cleaned$TenantID <- as.character(cleaned$TenantID)
cleaned$PropertyID <- as.character(cleaned$PropertyID)
cleaned$PropertyManagerID <- as.character(cleaned$PropertyManagerID)

# ApplicationDate and MoveInDate are already Date format.
# Convert DateOfBirth to Date format.
cleaned$DateOfBirth <- as.Date(cleaned$DateOfBirth)

# Check the updated data types.
str(cleaned)


# ------------------------------------------------------------
# STEP 7: CLEAN PLACEHOLDER AND INVALID VALUES
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC8 : Test Scenario : Missing and invalid value handling
# Verify that numeric placeholders and invalid categorical
# labels are replaced with NA and that missing values are
# counted per column.
# Validation rules or points :
#   - No -999 placeholder remains in the numerical columns.
#   - TenantRating 1,088; Age 998; LeaseMonths 951; MonthlyRent
#     981; RentalDiscount 998.
#   - TenantType 13; Gender 10; Region 11; PropertyType 15;
#     LeaseDeliveryMethod 5; PaymentMethod 16.
#   - ID and date columns have no missing values.
#   - Edge case (boundary) a column with no invalid values keeps a
#     count of 0.
#   - Edge case (invalid data) both placeholders and invalid
#     labels end as NA, so they are counted together.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Replace -999 with NA in numerical columns.
cleaned$TenantRating[cleaned$TenantRating == -999] <- NA
cleaned$Age[cleaned$Age == -999] <- NA
cleaned$LeaseMonths[cleaned$LeaseMonths == -999] <- NA
cleaned$MonthlyRent[cleaned$MonthlyRent == -999] <- NA
cleaned$RentalDiscount[cleaned$RentalDiscount == -999] <- NA

# Replace invalid labels with NA in categorical columns.
# UNKNOWN is treated as unavailable in this cleaning approach.
invalid_labels <- c("XXX", "ERROR", "INVALID", "UNKNOWN")

cleaned$TenantType[cleaned$TenantType %in% invalid_labels] <- NA
cleaned$LeaseDeliveryMethod[
  cleaned$LeaseDeliveryMethod %in% invalid_labels
] <- NA
cleaned$Gender[cleaned$Gender %in% invalid_labels] <- NA
cleaned$Region[cleaned$Region %in% invalid_labels] <- NA
cleaned$PropertyType[cleaned$PropertyType %in% invalid_labels] <- NA
cleaned$PaymentMethod[cleaned$PaymentMethod %in% invalid_labels] <- NA

# Count missing values after cleaning.
colSums(is.na(cleaned))


# ------------------------------------------------------------
# STEP 8: RUN LOGICAL AND CROSS-FIELD CHECKS
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC9 : Test Scenario : Logical and business-rule checks
# Verify that age, lease duration, rent, discount and date-of-
# birth values follow the business rules.
# Validation rules or points :
#   - Age below 18 = 0.
#   - Lease duration <= 0 = 0.
#   - Negative MonthlyRent = 1.
#   - Negative RentalDiscount = 0.
#   - Discount greater than rent = 22.
#   - DateOfBirth after ApplicationDate = 0.
#   - Edge case (boundary) Age = 18 and LeaseMonths = 1 are valid
#     and not counted.
#   - Edge case (invalid data) NA values are ignored (na.rm =
#     TRUE).
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Count records where age is below 18.
# Treat this as a possible issue only if the business rule
# requires tenants to be at least 18 years old.
sum(cleaned$Age < 18, na.rm = TRUE)

# Check for zero or negative lease duration.
sum(cleaned$LeaseMonths <= 0, na.rm = TRUE)

# Check for negative rent and discount values.
sum(cleaned$MonthlyRent < 0, na.rm = TRUE)
sum(cleaned$RentalDiscount < 0, na.rm = TRUE)

# Check whether the discount is greater than the monthly rent.
# This assumes both values use the same monthly basis.
sum(cleaned$RentalDiscount > cleaned$MonthlyRent, na.rm = TRUE)

# Check whether date of birth is after the application date.
sum(cleaned$DateOfBirth > cleaned$ApplicationDate, na.rm = TRUE)


# ------------------------------------------------------------
# STEP 9: CREATE NEW VARIABLES
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC10 : Test Scenario : Creating derived variables
# Verify that the new variables (days to move-in, application
# month and year, net monthly rent and total lease value) are
# created correctly.
# Validation rules or points :
#   - DaysToMoveIn in the sample ranges from 6 to 22 days.
#   - Month name and year are extracted correctly.
#   - NetMonthlyRent and TotalLeaseValue are calculated correctly.
#   - Where an input is NA the result is NA (second sample
#     record).
#   - Edge case (boundary) DaysToMoveIn = 0 for same-day move-in.
#   - Edge case (invalid data) negative DaysToMoveIn results from
#     the date-sequence defects found in TC06.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Calculate the number of days between application and move-in.
cleaned$DaysToMoveIn <-
  as.numeric(cleaned$MoveInDate - cleaned$ApplicationDate)

# Extract the application month.
cleaned$ApplicationMonth <-
  format(cleaned$ApplicationDate, "%B")

# Extract the application year.
cleaned$ApplicationYear <-
  format(cleaned$ApplicationDate, "%Y")

# Calculate the net monthly rent.
cleaned$NetMonthlyRent <-
  cleaned$MonthlyRent - cleaned$RentalDiscount

# Calculate the total lease value.
cleaned$TotalLeaseValue <-
  cleaned$NetMonthlyRent * cleaned$LeaseMonths

# Check the new columns.
head(cleaned[c("DaysToMoveIn", "ApplicationMonth",
               "ApplicationYear", "NetMonthlyRent",
               "TotalLeaseValue")])


# ------------------------------------------------------------
# STEP 10: CHECK FOR OUTLIERS
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC11 : Test Scenario : Monthly rent outlier detection
# Verify that monthly rent values outside the 1.5 x IQR limits
# are identified.
# Validation rules or points :
#   - Limits are calculated from the non-missing rent values.
#   - Number of values outside the limits = 1.
#   - The flagged value is treated as a potential outlier for
#     review, not automatically as an error.
#   - Edge case (boundary) values exactly equal to a limit are not
#     counted as outliers.
#   - Edge case (invalid data) NA values are excluded from
#     quartiles and the count.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Use the IQR method to identify unusually low or high rent values.
# An outlier is a value to investigate, not automatically an error.

Q1 <- quantile(cleaned$MonthlyRent, 0.25, na.rm = TRUE)
Q3 <- quantile(cleaned$MonthlyRent, 0.75, na.rm = TRUE)

IQR_value <- Q3 - Q1

lower_limit <- Q1 - 1.5 * IQR_value
upper_limit <- Q3 + 1.5 * IQR_value

# Count the rent values outside the limits.
sum(cleaned$MonthlyRent < lower_limit |
      cleaned$MonthlyRent > upper_limit, na.rm = TRUE)


# ------------------------------------------------------------
# STEP 11: SCALE NUMERICAL DATA
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC12 : Test Scenario : Data scaling and standardisation
# Verify that Min-Max scaling gives values between 0 and 1 and
# that rent Z-scores are calculated.
# Validation rules or points :
#   - All Min-Max values fall between 0 and 1.
#   - Z-score shows the distance from the mean in standard
#     deviations.
#   - First record Z-score is approximately -1.56.
#   - Edge case (boundary) the minimum rent scales to 0 and the
#     maximum rent scales to 1.
#   - Edge case (invalid data) remaining NA rents return NA in
#     both scaled columns.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Min-max scaling changes values to a range from 0 to 1.
# Example shown using MonthlyRent.

minimum_rent <- min(cleaned$MonthlyRent, na.rm = TRUE)
maximum_rent <- max(cleaned$MonthlyRent, na.rm = TRUE)

cleaned$MonthlyRent_MinMax <-
  (cleaned$MonthlyRent - minimum_rent) /
  (maximum_rent - minimum_rent)

# Z-score scaling uses the mean and standard deviation.
average_rent <- mean(cleaned$MonthlyRent, na.rm = TRUE)
rent_sd <- sd(cleaned$MonthlyRent, na.rm = TRUE)

cleaned$MonthlyRent_ZScore <-
  (cleaned$MonthlyRent - average_rent) / rent_sd

# View the original and scaled values.
head(cleaned[c("MonthlyRent", "MonthlyRent_MinMax",
               "MonthlyRent_ZScore")])


# ------------------------------------------------------------
# STEP 12: ADD LOOKUP INFORMATION
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC13 : Test Scenario : Lookup and referential validation
# Verify that the lookup tables are joined without losing rows
# and that unmatched values are counted.
# Validation rules or points :
#   - All source rows are retained after both joins.
#   - Matching records receive the lookup description.
#   - Records with no region description = 11.
#   - Records with no property category = 15.
#   - Edge case (boundary) a lookup key with no matching record
#     returns NA, not an error.
#   - Edge case (invalid data) NA or invalid Region and
#     PropertyType values remain unmatched.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# These are example lookup tables.
# Confirm that the mappings match the dataset before using them.

region_lookup <- data.frame(
  Region = c("N", "S", "E", "W"),
  RegionName = c("North", "South", "East", "West")
)

property_lookup <- data.frame(
  PropertyType = c("Apartment", "House", "Office", "Retail"),
  PropertyCategory = c("Residential", "Residential",
                       "Commercial", "Commercial")
)

# Add the region descriptions.
cleaned <- merge(cleaned, region_lookup,
                 by = "Region", all.x = TRUE)

# Add the property categories.
cleaned <- merge(cleaned, property_lookup,
                 by = "PropertyType", all.x = TRUE)

# Check for values that did not match the lookup tables.
# NA values here indicate unmatched or missing lookup information.
sum(is.na(cleaned$RegionName))
sum(is.na(cleaned$PropertyCategory))


# ------------------------------------------------------------
# STEP 13: REVIEW THE CLEANED DATA AND CREATE GRAPHS
# ------------------------------------------------------------

# Install and load ggplot2.
install.packages("ggplot2")
library(ggplot2)

# Compare the row counts.
cat("Original rows:", nrow(raw), "\n")
cat("Rows after duplicate removal:",
    nrow(data_no_duplicates), "\n")
cat("Rows in prepared data:", nrow(cleaned), "\n")

# ------------------------------------------------------------
# TC14 : Test Scenario : Monthly rent distribution (histogram)
# Verify that the distribution of monthly rent can be visualised
# and that unusual values are identifiable.
# Validation rules or points :
#   - Histogram shows most rents concentrated approximately
#     between 0 and 500.
#   - Histogram shows an extreme value near -999.
#   - Edge case (boundary) extreme values stretch the axis and are
#     visible as isolated points.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Graph 1: Distribution of monthly rent.
ggplot(cleaned, aes(x = MonthlyRent)) +
  geom_histogram(bins = 30, na.rm = TRUE) +
  labs(
    title = "Distribution of Monthly Rent",
    x = "Monthly Rent",
    y = "Number of Records"
  ) +
  theme_minimal()

# ------------------------------------------------------------
# TC15 : Test Scenario : Monthly rent by property type (boxplot)
# Verify that monthly rent can be compared across property types
# and that unusual values are identifiable.
# Validation rules or points :
#   - Boxplot medians and spreads are broadly similar across
#     property types.
#   - Boxplot reveals the -999 placeholder and an NA property-type
#     category.
#   - Edge case (invalid data) NA PropertyType appears as its own
#     category.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Graph 2: Monthly rent by property type.
ggplot(cleaned, aes(x = PropertyType, y = MonthlyRent)) +
  geom_boxplot(na.rm = TRUE) +
  labs(
    title = "Monthly Rent by Property Type",
    x = "Property Type",
    y = "Monthly Rent"
  ) +
  theme_minimal()


# ------------------------------------------------------------
# STEP 14:  MISSING DATA PATTERN
# ------------------------------------------------------------

  # ------------------------------------------------------------
  # TC16 : Test Scenario : Missing-data pattern analysis
  # Verify that the combinations of missing values across columns
  # are identified.
  # Validation rules or points :
  #   - 6,282 records have no missing values across the displayed
  #     columns.
  #   - Other records show missing values in combinations of Age,
  #     RentalDiscount, TenantRating, MonthlyRent and LeaseMonths.
  #   - Edge case (boundary) a column with no missing values does
  #     not appear in any missing combination.
  #   - Edge case (invalid data) several columns missing in the same
  #     record appear as a single pattern.
  # R code :
  #   See the commands directly below this block.

  # ------------------------------------------------------------

  # Install and load mice.
  install.packages("mice")
  library(mice)

  # Display the pattern of missing values.
  md.pattern(cleaned)



# ------------------------------------------------------------
# STEP 15: SAVE THE CLEANED DATA
# ------------------------------------------------------------

# ------------------------------------------------------------
# TC17 : Test Scenario : Export and save outputs
# Verify that the cleaned dataset and the missing-value summary
# are exported and that a completion message is displayed.
# Validation rules or points :
#   - property_management_cleaned.csv is saved in the output
#     folder.
#   - missing_values_summary.csv is saved in the output folder.
#   - Cleaned dataset contains 10,500 records.
#   - Completion message "The data preparation steps are
#     complete." is displayed.
#   - Edge case (boundary) the folder already exists, so
#     showWarnings = FALSE prevents a warning.
#   - Edge case (invalid data) row names are excluded (row.names =
#     FALSE) so no extra column is added.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

# Create an output folder if it does not exist.
dir.create("output", showWarnings = FALSE)

# Save the cleaned dataset as a CSV file.
write.csv(cleaned,
          "output/property_management_cleaned.csv",
          row.names = FALSE)

# Save a summary of missing values.
missing_summary <- data.frame(
  Column = names(cleaned),
  MissingValues = colSums(is.na(cleaned))
)

write.csv(missing_summary,
          "output/missing_values_summary.csv",
          row.names = FALSE)

# Display a completion message.
cat("The data preparation steps are complete.\n")


# ------------------------------------------------------------
# STEP 16: EDGE CASE TESTS
# ------------------------------------------------------------

# Edge cases are values at the extreme ends or boundaries of the
# valid input range. Small test vectors are used here so that the
# expected result of each check is known in advance. These tests
# do not change the dataset.

# ------------------------------------------------------------
# EC1 : Edge Case : Uniqueness boundary: unique IDs vs a duplicated ID
# Verify that a set of unique IDs returns no duplicates and that
# a repeated ID is detected.
# Validation rules or points :
#   - ID = c(1, 2, 3, 4, 5) is valid: 0 duplicates.
#   - ID = c(1, 2, 2, 4, 5) is invalid: 1 duplicate.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_ids_valid <- c(1, 2, 3, 4, 5)
ec_ids_dup <- c(1, 2, 2, 4, 5)
sum(duplicated(ec_ids_valid))
sum(duplicated(ec_ids_dup))


# ------------------------------------------------------------
# EC2 : Edge Case : Categorical boundary: permitted and unexpected Gender labels
# Verify that only the permitted Gender codes M and F pass the
# category check and that unexpected labels fail.
# Validation rules or points :
#   - Gender = "M" is valid.
#   - Gender = "F" is valid.
#   - Gender = "UNKNOWN" is invalid.
#   - Gender = "XXX" is invalid.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_gender <- c("M", "F", "UNKNOWN", "XXX")
ec_gender %in% c("M", "F")


# ------------------------------------------------------------
# EC3 : Edge Case : String length boundary: 1 to 20 characters
# Verify that text of 1 to 20 characters passes the length check
# and that empty or 21-character text fails.
# Validation rules or points :
#   - Length 0 (empty text) is invalid: just below the minimum.
#   - Length 1 ("a") is valid: minimum length.
#   - Length 20 ("abcdefghijklmnopqrst") is valid: maximum length.
#   - Length 21 ("abcdefghijklmnopqrstu") is invalid: just above
#     the maximum.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_text <- c("", "a", "abcdefghijklmnopqrst", "abcdefghijklmnopqrstu")
nchar(ec_text)
nchar(ec_text) >= 1 & nchar(ec_text) <= 20


# ------------------------------------------------------------
# EC4 : Edge Case : Date range boundary: 1900-01-01 to today
# Verify that dates from 1900-01-01 up to today pass the range
# check and that dates outside the range fail.
# Validation rules or points :
#   - Date = "1899-12-31" is invalid: just before the earliest
#     valid date.
#   - Date = "1900-01-01" is valid: earliest valid date.
#   - Date = Sys.Date() is valid: latest valid date.
#   - Date = Sys.Date() + 1 is invalid: just after the latest
#     valid date.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_dates <- c(as.Date(c("1899-12-31", "1900-01-01")),
              Sys.Date(), Sys.Date() + 1)
ec_dates >= as.Date("1900-01-01") & ec_dates <= Sys.Date()


# ------------------------------------------------------------
# EC5 : Edge Case : Date sequence boundary: later, equal and earlier move-in
# Verify that a move-in date on or after the application date is
# not flagged and that an earlier move-in date is flagged.
# Validation rules or points :
#   - MoveInDate after ApplicationDate is valid (not flagged).
#   - MoveInDate equal to ApplicationDate is a boundary case and
#     is not flagged (the rule flags only earlier dates).
#   - MoveInDate before ApplicationDate is invalid (flagged).
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_application <- as.Date("2023-01-01")
ec_movein <- as.Date(c("2023-01-02", "2023-01-01", "2022-12-31"))
ec_movein < ec_application


# ------------------------------------------------------------
# EC6 : Edge Case : Numeric boundary: Age from 18 to 120
# Verify that ages from 18 to 120 pass the age check and that
# ages just outside the range fail.
# Validation rules or points :
#   - Age = 17 is invalid: just below the minimum.
#   - Age = 18 is valid: minimum boundary.
#   - Age = 120 is valid: maximum boundary.
#   - Age = 121 is invalid: just above the maximum.
# R code :
#   See the commands directly below this block.

# ------------------------------------------------------------

ec_age <- c(17, 18, 120, 121)
ec_age >= 18 & ec_age <= 120

# ------------------------------------------------------------
#                      END OF SCRIPT
# ------------------------------------------------------------

