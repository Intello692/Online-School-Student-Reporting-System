using Microsoft.Maui.Storage;
using System;
using System.Collections.ObjectModel;
using System.IO;
using ClosedXML.Excel;
using Google.Cloud.Firestore;
using System.Collections.Generic;
using System.Threading.Tasks;
namespace StudentIncidentReport
{
    public partial class MainPage : ContentPage
    {
        private ObservableCollection<string> involvedPersons = new ObservableCollection<string>();
        private FirestoreService firestoreService;

        public MainPage()
        {
            InitializeComponent();
            listViewInvolvedPersons.ItemsSource = involvedPersons;

            // Attach event handler for grade level picker
            pickerGradeLevel.SelectedIndexChanged += OnGradeLevelChanged;

            // Load saved Grade 11 strand (if exists)
            if (Preferences.ContainsKey("SavedGrade11Strand"))
            {
                pickerStrand.SelectedItem = Preferences.Get("SavedGrade11Strand", "");
            }

            // Initialize Firestore Service
            firestoreService = new FirestoreService();
        }

        // Firestore service class for connecting to Firebase
        public class FirestoreService
        {
            private FirestoreDb db;

            public FirestoreService()
            {
                string path = Path.Combine(AppContext.BaseDirectory, "studentincidentreport-firebase-adminsdk-fbsvc-b9d57b4cac.json");

                Console.WriteLine($"Looking for JSON file at: {path}");
                Environment.SetEnvironmentVariable("GOOGLE_APPLICATION_CREDENTIALS", path);
                db = FirestoreDb.Create("studentincidentreport"); // Replace with your actual Firebase project ID

                if (db == null)
                {
                    throw new Exception("Firestore initialization failed.");
                }

                Console.WriteLine("Connected to Firestore!");
            }

            public async Task AddReport(Dictionary<string, object> reportData)
            {
                DocumentReference docRef = db.Collection("incident_reports").Document();
                await docRef.SetAsync(reportData);
                Console.WriteLine("Report added to Firestore!");
            }
        }

        private void OnAddPersonClicked(object sender, EventArgs e)
        {
            string newPerson = entryInvolvedPerson.Text?.Trim();
            if (!string.IsNullOrEmpty(newPerson) && !involvedPersons.Contains(newPerson))
            {
                involvedPersons.Add(newPerson);
                entryInvolvedPerson.Text = "";
            }
        }

        private void OnRemovePersonClicked(object sender, EventArgs e)
        {
            string personToRemove = (sender as Button)?.CommandParameter as string;
            if (!string.IsNullOrEmpty(personToRemove))
            {
                involvedPersons.Remove(personToRemove);
            }
        }

        private void OnGradeLevelChanged(object sender, EventArgs e)
        {
            Picker picker = sender as Picker;
            if (picker != null)
            {
                int selectedGradeIndex = picker.SelectedIndex;

                if (selectedGradeIndex >= 10) // Grade 11 or 12
                {
                    pickerStrand.IsVisible = true;
                    entrySection.IsVisible = false;
                    pickerStrand.IsEnabled = true; // Ensure Grade 12 can select strand
                }
                else // Grade 10 and below
                {
                    pickerStrand.IsVisible = false;
                    entrySection.IsVisible = true;
                }
            }
        }

        private async void OnSubmitClicked(object sender, EventArgs e)
        {
            // VALIDATION: Ensure all required fields are filled
            if (string.IsNullOrWhiteSpace(entryReportedBy.Text))
            {
                await DisplayAlert("Error", "Please enter the name of the reporter.", "OK");
                return;
            }

            if (pickerGradeLevel.SelectedIndex == -1)
            {
                await DisplayAlert("Error", "Please select a grade level.", "OK");
                return;
            }

            if (pickerGradeLevel.SelectedIndex >= 10) // Grade 11 & 12 require strand selection
            {
                if (pickerStrand.SelectedItem == null)
                {
                    await DisplayAlert("Error", "Please select a strand.", "OK");
                    return;
                }
            }
            else // Grade 10 & below require section input
            {
                if (string.IsNullOrWhiteSpace(entrySection.Text))
                {
                    await DisplayAlert("Error", "Please enter the section.", "OK");
                    return;
                }
            }

            if (pickerPlace.SelectedItem == null)
            {
                await DisplayAlert("Error", "Please select the place of the incident.", "OK");
                return;
            }

            if (pickerIncidentType.SelectedItem == null)
            {
                await DisplayAlert("Error", "Please select the type of incident.", "OK");
                return;
            }

            if (string.IsNullOrWhiteSpace(editorDescription.Text))
            {
                await DisplayAlert("Error", "Please enter a description of the incident.", "OK");
                return;
            }

            // SAVE Grade 11 strand for Grade 12 persistence
            if (pickerGradeLevel.SelectedIndex == 10) // Grade 11
            {
                Preferences.Set("SavedGrade11Strand", pickerStrand.SelectedItem?.ToString());
            }

            // Save the report to Excel
            SaveReportToExcel();

            // Build a report data dictionary for Firestore
            var reportData = new Dictionary<string, object>
            {
                { "reportedBy", entryReportedBy.Text },
                { "gradeLevel", pickerGradeLevel.SelectedItem?.ToString() },
                { "strandOrSection", pickerGradeLevel.SelectedIndex >= 10 ? pickerStrand.SelectedItem?.ToString() : entrySection.Text },
                { "email", entryEmail.Text },
                { "involvedPersons", involvedPersons },
                { "incidentPlace", pickerPlace.SelectedItem?.ToString() },
                { "incidentType", pickerIncidentType.SelectedItem?.ToString() },
                { "description", editorDescription.Text },
                { "dateOfIncident", dateIncident.Date.ToString("yyyy-MM-dd") },
                { "timeOfIncident", timeIncident.Time.ToString() },
                { "timestamp", Timestamp.GetCurrentTimestamp() } // Firestore timestamp
            };

            // Save the report to Firestore
            await firestoreService.AddReport(reportData);

            // SUCCESS MESSAGE
            await DisplayAlert("Success", "Incident report submitted successfully!", "OK");

            // RESET FORM AFTER SUBMISSION
            ResetForm();
        }

        private void SaveReportToExcel()
        {
            string filePath = @"C:\Users\kate\Desktop\StudentIncidentApp\Reports\IncidentReports.xlsx";

            XLWorkbook workbook;
            IXLWorksheet worksheet;

            // Check if file exists
            if (File.Exists(filePath))
            {
                workbook = new XLWorkbook(filePath); // Load existing workbook
                worksheet = workbook.Worksheet(1);   // Use the first worksheet
            }
            else
            {
                workbook = new XLWorkbook();
                worksheet = workbook.Worksheets.Add("Incident Reports");

                // Add headers if file is newly created
                worksheet.Cell(1, 1).Value = "Reported By";
                worksheet.Cell(1, 2).Value = "Grade Level";
                worksheet.Cell(1, 3).Value = "Strand/Section";
                worksheet.Cell(1, 4).Value = "Incident Place";
                worksheet.Cell(1, 5).Value = "Incident Type";
                worksheet.Cell(1, 6).Value = "Description";
                worksheet.Cell(1, 7).Value = "Date";
                worksheet.Cell(1, 8).Value = "Time";
            }

            // Find the next empty row
            int lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;
            int newRow = lastRow + 1;

            // Save form data to Excel
            worksheet.Cell(newRow, 1).Value = entryReportedBy.Text;
            worksheet.Cell(newRow, 2).Value = pickerGradeLevel.SelectedItem?.ToString();
            worksheet.Cell(newRow, 3).Value = pickerGradeLevel.SelectedIndex >= 10
                ? pickerStrand.SelectedItem?.ToString() // Always get selected strand
                : entrySection.Text;
            worksheet.Cell(newRow, 4).Value = pickerPlace.SelectedItem?.ToString();
            worksheet.Cell(newRow, 5).Value = pickerIncidentType.SelectedItem?.ToString();
            worksheet.Cell(newRow, 6).Value = editorDescription.Text;
            worksheet.Cell(newRow, 7).Value = dateIncident.Date.ToString("yyyy-MM-dd");
            worksheet.Cell(newRow, 8).Value = timeIncident.Time.ToString();

            // Save Excel file
            workbook.SaveAs(filePath);
        }

        private void ResetForm()
        {
            entryReportedBy.Text = "";
            pickerGradeLevel.SelectedIndex = -1;
            entrySection.Text = "";
            pickerStrand.SelectedIndex = -1;
            pickerStrand.IsVisible = false;
            entrySection.IsVisible = false;
            entryEmail.Text = "";
            involvedPersons.Clear();
            dateIncident.Date = DateTime.Now;
            timeIncident.Time = DateTime.Now.TimeOfDay;
            pickerPlace.SelectedIndex = -1;
            pickerIncidentType.SelectedIndex = -1;
            editorDescription.Text = "";
        }
    }
}
