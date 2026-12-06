# Excel Report

This report approaches these following points:
1. [Device compliance](https://github.com/bhagyasree-9/Excel/blob/main/report-en.md#1-device-compliance)
2. [Battery and device health](https://github.com/bhagyasree-9/Excel/blob/main/report-en.md#2-battery-and-device-health)
3. [Disk usage](https://github.com/bhagyasree-9/Excel/blob/main/report-en.md#3-disk-usage)

## 1. Device Compliance

For device compliance, these following elements were considered as *devices*:
- Laptops
- Tablets
- Mobiles

Two conditions were required for a device to be compliant:
1. Its OS version had to be compliant.
2. Its Chrome version had to be compliant.

The following columns were used to determine whether a device was compliant:

- **OS_Version**: Specifies the device's operating system version.
- **Chrome_Version**: Specifies the device's Chrome version.
- **OS_Compliance**: Uses XLOOKUP() to check the device's OS version against a reference table containing OS versions and their corresponding compliance status (`TRUE` or `FALSE`).
- **Chrome_Compliance**: Uses `IFERROR()`, `NUMBERVALUE()`, and `TEXTBEFORE()` to determine whether the device's Chrome version meets the minimum required version of `140.0.0.0`.
- **Compliance**: Returns `TRUE` if both `OS_Compliance` and `Chrome_Compliance` are `TRUE`; otherwise, it returns `FALSE`.
- **Reason**: Uses `IF()` statements to identify whether a device is non-compliant due to its OS version, Chrome version, or both.

### 1.1. OS Version Compliance

The OS versions were extracted into a new table using Excel's `UNIQUE()` function. A second column was then added, in which each OS version was manually assigned a `TRUE` or `FALSE` value depending on whether it was considered compliant.

### 1.2. Chrome Version Compliance

Any Chrome version older than 140.0.0.0 was considered non-compliant. The `IF()` and `TEXTSPLIT()` functions were used to evaluate each Chrome version against this requirement, returning `TRUE` if the version was compliant and `FALSE` otherwise.

### 1.3. Results

![Device Compliance](./images/en/device-compliance.png)

Using a Pivot table, the devices were sorted into three categories: *Compliant*, *Non-compliant* or *Not a device*. The chart generated from it shows that there are 234 non-compliant devices, 140 compliant devices and 126 elements that are not devices.

To identify why the 234 devices are non-compliant, another Pivot table was created. This time, it counts the occurrences of each entry in the *Reason* column of the data table.

![Reasons for non-compliance](./images/en/non-compliance-reason.png)

Among the 234 non-compliant devices, 15 have a non-compliant Chrome version, 105 have a non-compliant OS version, and the remaining devices have both non-compliant OS and Chrome versions.

## 2. Battery and Device Health

For the devices' health, these folloing elements were considered as *devices*:
- Laptops
- Tablets
- Mobiles
- Headphones

Battery and device health were considered using these 2 points:
1. The battery must be above a predefined health threshold to be considered healthy.
2. The device must have more than 365 days remaining until its defined end date to be considered healthy from a lifecycle perspective.

The following columns were used to consider a device's health:
- **Battery_mAH**: The battery's current estimated capacity
- **Design_Battery_mAH**: The battery's original estimated capacity
- **Battery_Health**: The battery's health in percentage calculated with the formula $ \frac{\text{Battery\_mAh}}{\text{Design\_Battery\_mAh}} $
- **Battery_Status**: The battery's status according to the value calculated in *Battery_Health*
- **End_Date**: The device's defined end date
- **Days_Until_End**: Uses the `DAYS()` function to calculate the number of days remaining for a device
- **Lifecycle_Status**: The device's lifecycle status according to the days remaining in *Days_Until_End*

### 2.1. Battery Status

*Battery_mAH* and *Design_Battery_mAH* were given values. The battery's capacity percentage was calculated in the *Battery_Health* column by using this formula: $ \frac{\text{Battery\_mAh}}{\text{Design\_Battery\_mAh}} $.
Then, the battery status was defined in the *Battery_Status* column by using the defined criteria in the table below:

| Battery Health | Battery Status |
| :------------: | :------------: |
| 90-100%        | **Excellent**  |
| 80-89%         | **Good**       |
| 70-79%         | **Degraded**   |
| Below 70%      | **Critical**   | 

### 2.2. Device Lifecycle Status

The *End_Date* column contained given date values. The remaining days were calculated using the `DAYS()` function and inserted in 
the *Days_Until_End* column. After that, the device's lifecycle status was set according to this table:

| Days Until End | Lifecycle Status |
| :---: | :---: |
More than 365 days | **Active**
Between 1 and 365 days | **Near End of Life**
Under 0 days and listed as active | **End of Life**
Under 0 days and listed as inactive | **Retired**

### 2.3. Results

![Battery Status](./images/en/battery-status.png)

Using a new Pivot table, devices were sorted into their battery section: *Excellent*, *Good*, *Degraded* or *Critical*. The chart generated from it shows the following: 54 device's batteries are excellent, while 129 have good battery capacity. On the other hand, 93 devices have degraded batteries and 121 devices' batteries are in a critical state.

Now, to check the devices' lifecycle, using the *Lifecycle_Status* column, another Pivot chart was generated:

![Lifecycle Status](./images/en/lifecycle-status.png)

It shows that 75% of the devices are *Active*, while 13% are *Near End of Life*, 6% are at *End of Life*, and the remaining 6% are *Retired*.

## 3. Disk Usage

For disk usage, the following elements were considered as *devices*:
- Laptops
- Tablets
- Mobiles

The following columns were used to determine a device's disk usage:
- **Storage_GB**: The disk's storage capacity in GB.
- **Storage_Used_GB**: The amount of used storage in GB.
- **Storage_Available_GB**: The remaining storage capacity, calculated using the *Storage_GB* and *Storage_Used_GB* columns.
- **Storage_Usage**: The percentage of storage used, calculated using the *Storage_GB* and *Storage_Used_GB* columns.
- **Storage_Status**: The status of a disk according to the value in *Storage_Usage*.

### 3.1. Storage Usage

While the amount of used storage in GB was given, the available amount in GB was calculated using this formula:

$ {\text{Storage\_GB}} - {\text{Storage\_Used\_GB}} $

The storage usage percentage was calculated in the *Storage_Usage* column using this formula:

$ \frac{\text{Storage\_Used\_GB}}{\text{Storage\_GB}} $

It was then used to define the disks' status.

### 3.2. Storage Status

The storage status of a disk was defined using the values obtained in *Storage_Usage*. Each disk was assigned a storage status according to this table:

| Storage Usage | Storage Status |
| :---: | :---: |
| 0-59% | **Low Usage** |
| 60-79% | **Moderate Usage** |
| 80-89% | **High Usage** |
| 90-100% | **Near Full** |

### 3.3. Results

![Disk Usage](./images/en/disk-usage.png)

Out of the 374 devices, 212 of their disks still have a lot of space remaining. 99 of them have moderate usage, 40 have high usage, and 23 of them are near full; these are the ones that would need to be inspected first.