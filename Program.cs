using System;
using System.Data;
using System.Text.RegularExpressions;
using Microsoft.VisualBasic.FileIO;

static DataTable GetDataTabletFromCSVFile(string csv_file_path)
{
    DataTable csvData = new DataTable();

    try
    {

        using (TextFieldParser csvReader = new TextFieldParser(csv_file_path))
        {
            csvReader.SetDelimiters(new string[] { "," });
            csvReader.HasFieldsEnclosedInQuotes = true;
            string[] colFields = csvReader.ReadFields();
            foreach (string column in colFields)
            {
                DataColumn datecolumn = new DataColumn(column);
                datecolumn.AllowDBNull = true;
                csvData.Columns.Add(datecolumn);
            }

            while (!csvReader.EndOfData)
            {
                string[] fieldData = csvReader.ReadFields();
                //Making empty value as null
                for (int i = 0; i < fieldData.Length; i++)
                {
                    if (fieldData[i] == "")
                    {
                        fieldData[i] = null;
                    }
                }
                csvData.Rows.Add(fieldData);
            }
        }
    }
    catch (Exception ex)
    {
        Console.Write(ex);
    }
    return csvData;
}
bool isMatchedBySubjectList(DataRow currentRow, string filePathForSubjects, List<DataRow> emailCreatorList)
{
    string contents = File.ReadAllText(filePathForSubjects);
    IEnumerable<string> currentSubjectList = contents.Split("\r\n");
    string[] currentRowStringArray = currentRow[33].ToString().Split(';');
    foreach (string currentSubject in currentRowStringArray)
    {
        if (currentSubjectList.Contains(currentSubject))
        {
            emailCreatorList.Add(currentRow);
            return true;
        }
    }
    return false;
}

void CreateHTMLTemplate(string templatePath, List<DataRow> currentTopicList, string currentTopic)
{
    // Build out the HTML that will be used to send the email
    string bodyOfEmail = "<html><head></head><body><h1>Here are the new titles available at your library on the subject of " + currentTopic + " for " + DateTime.Now.Month + " " + DateTime.Now.Year + "</h1><table>";
    // Append each new row to the HTML table from the currentTopicList
    foreach(DataRow newItemRow in currentTopicList) {
        string summaryOfItem = "";
        // Check if the item has a summary exists for the title
        if (newItemRow[19].ToString().IndexOf("Summary:") >= 0)
        {
            // Get summary from field
            int lengthOfSummary = newItemRow[19].ToString().IndexOf("\"\", \"staffOnly\"", newItemRow[19].ToString().IndexOf("Summary:")) - newItemRow[19].ToString().IndexOf("Summary:") - 8;
            summaryOfItem = newItemRow[19].ToString().Substring(newItemRow[19].ToString().IndexOf("Summary:") + 8, lengthOfSummary - 1).Replace(@"\", "").Replace("\"", "").Replace(";", "").Replace("\'", "");
            bodyOfEmail += "<tr><td>" + newItemRow[26] + "</td><td>" + newItemRow[22] + "</td><td>" + summaryOfItem + "</td></tr>";
        }
        else
        {
            bodyOfEmail += "<tr><td>" + newItemRow[26] + "</td><td>" + newItemRow[22] + "</td><td></td></tr>";
        }
    }
    // Close the remaining tags
    bodyOfEmail += "</table></body></html>";
    // Save the file
    File.WriteAllText(templatePath, bodyOfEmail);
}

void Main()
{
    string? csv_file_path = Console.ReadLine();
    DataTable csvData = GetDataTabletFromCSVFile(csv_file_path ?? "");
    // Verify the rows have loaded in
    Console.WriteLine("Rows count:" + csvData.Rows.Count);
    //Build out the arrays needed for each subject
    List<DataRow> artList = [];
    List<DataRow> biologyList = [];
    List<DataRow> businessList = [];
    List<DataRow> chemistryList = [];
    List<DataRow> computerITList = [];
    List<DataRow> educationList = [];
    List<DataRow> fictionList = [];
    List<DataRow> forensicsList = [];
    List<DataRow> geoscienceList = [];
    List<DataRow> historyList = [];
    List<DataRow> humanitiesList = [];
    List<DataRow> hperList = [];
    List<DataRow> idtList = [];
    List<DataRow> interList = [];
    List<DataRow> mathList = [];
    List<DataRow> musicList = [];
    List<DataRow> nursingList = [];
    List<DataRow> performanceList = [];
    List<DataRow> physcList = [];
    List<DataRow> physicsList = [];
    List<DataRow> politicsList = [];
    List<DataRow> slimList = [];
    List<DataRow> unableToDetermineList = [];
    // The list by isMatchedBySubjectList come from https://emporia-my.sharepoint.com/:x:/r/personal/jgage1_emporia_edu/Documents/Subject%20Headings%20FOLIO.xlsx?d=w493db5b52466497ab580ed6cfbb6d518&csf=1&web=1&e=HlMUjV but they were last pulled from FOLIO on 6/18/25 and the files are created by GenerateSubjectList
    foreach (DataRow itemRow in csvData.Rows)
    {
        // Pull subjectString from row
        var subjectSelection = itemRow[33];
        // Check if null or empty add to unableToDetermineList else try and sort it
        // Because items can overlap sections we need to use the if else and not a switch so one item can be appended to mulitple lists
        if (subjectSelection == null || subjectSelection.ToString() == "")
        {
            unableToDetermineList.Add(itemRow);
        }
        else
        {
            string subjectSelectionString = subjectSelection.ToString();
            // This variable is to check if the item has not been added to a list and if it hasn't been add it to the unableToDetermineList
            // This is also the way to excecute the sort into each subject because string length would be to long on the variables
            bool matchedSubjectList = isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\ArtSubjects.txt", artList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\BusinessSubjects.txt", biologyList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\BusinessSubjects.txt", businessList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\ChemistrySubjects.txt", chemistryList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\ComputerSubjects.txt", computerITList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\EducationSubjects.txt", educationList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\FictionSubjects.txt", fictionList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\ForensicsSubjects.txt", forensicsList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\GeoscienceSubjects.txt", geoscienceList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\HistorySubjects.txt", historyList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\HPERSubjects.txt", hperList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\HumanitiesSubjects.txt", humanitiesList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\IDTSubjects.txt", idtList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\InterDisSubjects.txt", interList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\MathSubjects.txt", mathList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\MusicSubjects.txt", musicList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\NursingSubjects.txt", nursingList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\PerformanceSubjects.txt", performanceList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\PhysicsSubjects.txt", physicsList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\PsychSubjects.txt", physcList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\PoliticsSubjects.txt", politicsList) || isMatchedBySubjectList(itemRow, @"C:\Users\jgage1\Downloads\SlimSubjects.txt", slimList);
            // Check to see if it has been added to any list if not append to undetermined list
            if (!matchedSubjectList)
            {
                unableToDetermineList.Add(itemRow);
            }
        }
    }
    // Now that all new items have been sorted create the email template checking if any rows exist
    Console.WriteLine("Select the folder the files will be saved in");
    string? fileSaveFolderLocation = Console.ReadLine();
    if (artList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewArtBooks.html", artList, "Art");
    }
    if (biologyList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewBiologyBooks.html", biologyList, "Biology");
    }
    if (businessList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewBusinessBooks.html", businessList, "Business");
    }
    if (chemistryList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewChemistryBooks.html", chemistryList, "Chemistry");
    }
    if (computerITList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewComputerScienceBooks.html", computerITList, "Computer Science");
    }
    if (educationList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewEducationBooks.html", educationList, "Education");
    }
    if (fictionList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewFictionBooks.html", fictionList, "Fiction");
    }
    if (forensicsList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"NewForensicsBooks.html", forensicsList, "Forensics");
    }
    if (geoscienceList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewEarthSciencesBooks.html", geoscienceList, "Earth Sciences");
    }
    if (historyList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewHistoryBooks.html", historyList, "History");
    }
    if (humanitiesList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewHumanitiesBooks.html", humanitiesList, "Humanities");
    }
    if (hperList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewHPERBooks.html", hperList, "HPER");
    }
    if (idtList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewIDTBooks.html", idtList, "IDT");
    }
    if (interList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewInterdisciplinaryStudiesBooks.html", interList, "Interdisciplinary Studies");
    }
    if (mathList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewMathBooks.html", mathList, "Math");
    }
    if (musicList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewMusicBooks.html", musicList, "Music");
    }
    if (nursingList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewNursingBooks.html", nursingList, "Nursing");
    }
    if (performanceList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewPerformanceBooks.html", performanceList, "Performance");
    }
    if (physcList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewPsychologyBooks.html", physcList, "Psychology");
    }
    if (physicsList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewPhysicsBooks.html", physicsList, "Physics");
    }
    if (politicsList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewPoliticsBooks.html", politicsList, "Politics");
    }
    if (slimList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\NewSLIMBooks.html", slimList, "SLIM");
    }
    if (unableToDetermineList.Count > 0)
    {
        CreateHTMLTemplate(fileSaveFolderLocation + @"\CannotSortBooks.html", unableToDetermineList, "Can not Sort");
    }
}

Main();