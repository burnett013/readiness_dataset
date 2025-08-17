# Air Force Unit Readiness Dataset

## 📌 Purpose
Using the concept of personnel and equipment readiness in the U.S. Air Foce as a backdrop, this dataset was created to explore and demonstrate proficiency in data and business analytics processes such as:
- Machine learning (ML) modeling
- Dashboard creation
- Advanced formula application
- Pivot table development
- And other future analytical functions

While the data is **dummy data**, it is structured to resemble realistic conditions as closely as possible without posing any security risk.  

For example:
- **Names** and **Pilot IDs** are fictitious.
- **Age** is aligned with **rank**, which in turn matches appropriate **years in service (YIS)**.
- **Squadron Name**, **Group**, **Wing**, **Unit Nickname**, **Command**, and **unit location** are mapped to actual U.S. Air Force units.
- **Aircraft** are assigned to the correct units based on publicly available information from both quantitative and qualitative research.
- **Aircraft Model**, **Name**, and **Manufacturer** are accurate to real-world specifications.

The initial objective was to establish Air Force readiness metrics for selected units. As the dataset expanded, it became clear that it could support additional analytical and visualization projects.

---

## 📂 Dataset Structure

### **Main Sheets**
- **`unit_readiness`** – The core dataset, containing readiness-related fields such as personnel readiness, aircraft readiness, and related metrics.
- **`main`** – Similar to `unit_readiness` but without readiness-specific fields.
  
### **Supporting Sheets**
- **`pilot_profile`** – Aggregated pilot demographic and service-related data.
- **`aircraft_profile`** – Aggregated aircraft details and specifications.
- **`individual_pilot_profile`** – Pilot-level data before aggregation.
- **`pilot_profile_extras`** – Additional dummy demographic and attribute data for potential future use.

---

## ⚙️ Dataset Creation Process

1. **Pilot Name and PilotID Generation**  
   **Name**: Created using a free-online name generator.
   **PilotID**: Created unique IDs for each pilot name using a sequencial format ranking from 1000 to 1998 (with more like to be add in the future)

2. **Demographic Ratios**  
   Determined distributions for:
   - Age (static number assigned based on target demographics)
   - Birthdate (day and month is randomly generated, year is a function of age)
   - Rank (as a function of age)  
   - Years in Service (as a function of age and rank)  
   - Gender  
   - Ethnicity  
   - Blood Type (random)
   - Height (in feet and inches and inches only) and Weight (in pounds)
   - Home State 
  
  [Demographic and ethnicity](https://www.zippia.com/air-force-pilot-jobs/demographics/) values were derived from published Air Force data.

  

3. **Data Mapping**
   Pilot data was created in `pilot_profile`, then pulled into `unit_readibess` using 
   ```excel
   =XLOOKUP(A2, pilot_profile!A:A, pilot_profile!R:R, "Not Found")
   ```
   Used lookup tables to ensure proper relationships between age, rank, and YIS:
   - **Rank from Age**:  
     ```excel
     =VLOOKUP(L2, pilot_overview!$A$3:$B$8, 2, TRUE)
     ```
   - **YIS from Rank & Age**:  
     ```excel
     =INDEX(pilot_overview!$C$29:$C$62,
       MATCH(1, (pilot_overview!$A$29:$A$62=F2)*(pilot_overview!$B$29:$B$62=L2), 0))
     ```

4. **Readiness Metrics**  
    - **Aircraft Readiness**:  
     ```excel
     =(MissionCapableAircraft / TotalAircraftAssigned)
     ```
    - **Personnel Readiness**:  
     ```excel
     =(DeployablePersonnel / AssignedPersonnel)
     ```
    - **C-Rating**:  
     ```excel
     =IF(AND(AJ2>=0.9, AM2>=0.9), "C1", IF(AND(AJ2>=0.8, AM2>=0.8), "C2", IF(AND(AJ2>=0.65, AM2>=0.65), "C3", IF(AND(AJ2>=0.5, AM2>=0.5), "C4", "C5"))))
     ```
5. **Readiness Metrics**      
The remaining column data was created using a combination of techniques. For example:
5.1 `EquipReadinessRating` and `TrainingReadinessRating` were initially generated usig `=RANDBETWEEN(x1,x2)`.
5.2 `TotalAircraftAssigned`	and `AssignedPersonnel` was a mathematical assumption made on believed unit assignments, then `MissionCapableAircraft` were randomly assigned values between 79% and 100%, and `DeployablePersonnel` between 90% and 100%. In reality, this is quite a bit above service-wide readiness numbers, but an assumption was made that a special operations squadron will maintain higher readiness than the average unit.
5.3 `AircraftReadiness` and `PersonnelReadiness` is simply `total assigned` divided by `mission capable`.
5.4 C_Rating is an aggreated value between C-1 and C-5, however only C-1 throough C-3 are represented in this dataset.
    - C1: Aircraft and Personnel readiness both ≥ 90%
    - C2: Both ≥ 80%
    - C3: Both ≥ 65%
    - C4: Both ≥ 50%
    - C5: Either metric is below 50%


6. **Special Note**
*This is a good place to re-iterate the purpose of this dataset, which is to act as a dynamic representation of hypothetical Air Force unit metrics which ultimately provide the technical medium by which Excel-manipulation strategies are explored. It is not intended to solve the issue of Air Force readiness, a vastly complex challenge. You can read more about the topic in this [Air & Space Forces Magazine article](https://www.airandspaceforces.com/air-force-mission-capable-rates-fiscal-2024/), or this one from [Defense News](https://www.defensenews.com/air/2025/03/06/air-force-aircraft-readiness-plunges-to-new-low-alarming-chief/)*

---

## 📖 Formulas Reference

This section documents the main formulas used throughout the project and their purpose.

### **Lookups**
- **XLOOKUP**
  ```excel
  =XLOOKUP(A2, pilot_profile!A:A, pilot_profile!R:R, "Not Found")
  ```
  Looks up PilotID and returns the corresponding value from the target column.  
  `"Not Found"` is returned if there is no match.

- **VLOOKUP (Rank from Age)**
  ```excel
  =VLOOKUP(L2, overview!$A$3:$B$8, 2, TRUE)
  ```
  Finds the appropriate rank based on the pilot's age using an approximate match.

- **INDEX/MATCH (YIS from Rank & Age)**
  ```excel
  =INDEX(overview!$C$29:$C$62, MATCH(1, (overview!$A$29:$A$62=F2)*(overview!$B$29:$B$62=L2), 0))
  ```
  Returns Years in Service for the combination of Rank and Age.

---

### **Conditional Logic**
Certain information was dismantled using at leaste the formulas below to be able to rearrage and concatenate it in a desired way as was done for column E (`Squadron_short`) in the `main` sheet. For example, `14th Weapons Squadron` became `14th WPS`.
- **Nested IF**: Checks squadron type and returns the appropriate label.
  ```excel
  =IF(A2="Weapons Squadron (WPS)","WPS",IF(A2="Special Operations Squadrons","SOS","NA"))
  ```

 It should be noted than an alteritive approach is to nested `IF` statements is `IFS`.
- **IFS**: Multi-condition check with cleaner syntax.
  ```excel
  =IFS(A2="Weapons Squadron (WPS)","WPS", A2="Special Operations Squadrons","SOS", TRUE,"NA")
  ```

---

### **Other Formulas**
A dependent dropdown was established using data validation and `=INDIRECT(SUBSTITUTE(C2," ","_"))` in the `aircraft_profile` sheet. 
These formulas were used and eventually discarded for various reasons.
##### **Combined Math + Text**
- **Difference with Descriptor**
  ```excel
  =(C3-E3) & " " & IF(E3<C3, "more", IF(E3>C3, "less", "NA"))
  ```
  Shows the difference between two values and appends a descriptor.

---

## 🚀 Future Plans
- Expand dataset to include **Weapons Squadrons (WPS)** with ~1,200 rows of realistic dummy data.
- Add additional readiness metrics and derived attributes.
- Develop dashboards and machine learning models using this dataset.
- Maintain updated GitHub repo for collaboration and shared use.
