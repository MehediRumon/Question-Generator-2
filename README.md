# Question Generator

A comprehensive application for generating MCQ (Multiple Choice Questions) and SAQ (Short Answer Questions) documents. Available as both a console application and a modern web application.

![Question Generator Web App](https://github.com/user-attachments/assets/dd4eb3f4-da3a-44a7-8b92-cca97f0f182d)

## 🎯 Features

### Document Generation
- **MCQ Generation**: Create multiple choice question documents with customizable subjects and sequences
- **SAQ Generation**: Create short answer question documents with Bangla and English support
- **Answer Tags**: Automatically add answer tags to existing Word documents
- **Subject Names**: Add subject names with serial numbers to question documents

### Two Application Modes
1. **Console Application** - Traditional desktop application (Windows)
2. **Web Application** - Modern browser-based interface with REST API

## 📦 Project Structure

```
Question-Generator-2/
├── QuestionGenerate/              # Console Application
│   ├── Program.cs                 # Console UI and main entry point
│   ├── McqQuestionGenerator.cs    # MCQ generation logic
│   ├── SaqQuestionGenerator.cs    # SAQ generation logic
│   └── Question/                  # Sample documents
│       ├── McqSample.docx
│       └── SaqSample.docx
│
└── QuestionGeneratorWebApp/       # Web Application
    ├── Controllers/               # API controllers
    ├── Services/                  # Business logic
    ├── wwwroot/                   # Static web files
    │   └── index.html            # Web UI
    ├── Question/                  # Sample documents
    └── README.md                  # Web app documentation
```

## 🚀 Getting Started

### Prerequisites

- .NET Framework 4.7.2+ (for console app) or .NET 8.0+ (for web app)
- Microsoft Word installed (for Office Interop functionality)
- Windows environment (required for Microsoft.Office.Interop.Word)

### Option 1: Web Application (Recommended)

The web application provides a modern, user-friendly interface accessible from any browser.

#### Running the Web App

1. Navigate to the web app directory:
   ```bash
   cd QuestionGeneratorWebApp
   ```

2. Restore dependencies:
   ```bash
   dotnet restore
   ```

3. Run the application:
   ```bash
   dotnet run
   ```

4. Open your browser and navigate to:
   - Web UI: `http://localhost:5000` or `https://localhost:5001`
   - API Documentation: `http://localhost:5000/swagger`

#### Web App Screenshots

**MCQ Generation**
![MCQ Generation](https://github.com/user-attachments/assets/dd4eb3f4-da3a-44a7-8b92-cca97f0f182d)

**SAQ Generation**
![SAQ Generation](https://github.com/user-attachments/assets/12c577cd-4068-4a55-a3e6-f2c75e12973b)

### Option 2: Console Application

The traditional console application for Windows desktop use.

#### Running the Console App

1. Open `QuestionGenerate.sln` in Visual Studio
2. Build the solution
3. Run the application
4. Follow the interactive menu to:
   - Generate MCQ documents
   - Generate SAQ documents
   - Add answer tags to existing documents
   - Add subject names to documents

## 📖 Usage Guide

### Generate MCQ Questions

**Console App:**
- Select option 3 from the menu
- Enter output folder path
- Specify number of questions (e.g., 100)
- Provide subject list (e.g., "phy, chem, math, bio")
- Provide sequence list (e.g., "1-25,26-50,51-75,76-100")

**Web App:**
- Navigate to "Generate MCQ" tab
- Fill in the form fields
- Click "Generate MCQ Document"
- Download the generated file

### Generate SAQ Questions

**Console App:**
- Select option 4 from the menu
- Enter output folder path
- Specify number of questions and marks
- Provide Bangla subject list (e.g., "পদার্থবিজ্ঞান, রসায়ন")
- Provide English subject list (e.g., "Phy,Chem")
- Provide sequence list (e.g., "1-50,51-100")

**Web App:**
- Navigate to "Generate SAQ" tab
- Fill in the form fields
- Click "Generate SAQ Documents"
- Download the generated files

### Add Answer Tags

**Console App:**
- Select option 1 from the menu
- Enter the file path of the Word document
- System automatically identifies and tags answers

**Web App:**
- Navigate to "Add Answer Tag" tab
- Upload a Word document (.docx)
- Click "Add Answer Tags"
- Download the modified document

### Add Subject Names

**Console App:**
- Select option 2 from the menu
- Enter the file path of the Word document
- Provide subject list and sequences
- System adds subject names to appropriate tables

**Web App:**
- Navigate to "Add Subject Name" tab
- Upload a Word document (.docx)
- Specify subject list and sequences
- Click "Add Subject Names"
- Download the modified document

## 🔌 API Documentation

The web application provides a REST API for programmatic access. Full API documentation is available at `/swagger` when running the application.

### Key Endpoints

- `POST /api/QuestionGenerator/generate-mcq` - Generate MCQ documents
- `POST /api/QuestionGenerator/generate-saq` - Generate SAQ documents
- `POST /api/QuestionGenerator/add-answer-tag` - Add answer tags (file upload)
- `POST /api/QuestionGenerator/add-subject-name` - Add subject names (file upload)
- `GET /api/QuestionGenerator/download/{fileName}` - Download generated files

See `QuestionGeneratorWebApp/README.md` for detailed API documentation.

## 🛠️ Technology Stack

### Console Application
- C# .NET Framework 4.7.2
- Microsoft.Office.Interop.Word 15.0

### Web Application
- ASP.NET Core 8.0
- Microsoft.Office.Interop.Word 15.0
- HTML5, CSS3, JavaScript (Vanilla)
- Swagger/OpenAPI for API documentation

## 📝 Configuration

### Default Settings

**MCQ Generation:**
- Questions: 100
- Subjects: "phy, chem, math, bio"
- Sequences: "1-25,26-50,51-75,76-100"

**SAQ Generation:**
- Questions: 100
- Marks: 2
- Bangla Subjects: "পদার্থবিজ্ঞান, রসায়ন"
- English Subjects: "Phy,Chem"
- Sequences: "1-50,51-100"

These defaults can be customized through the UI or API requests.

## 🔧 Development

### Building from Source

**Console App:**
```bash
cd QuestionGenerate
dotnet build QuestionGenerate.csproj
```

**Web App:**
```bash
cd QuestionGeneratorWebApp
dotnet build
```

### Running Tests

Currently, there are no automated tests. Manual testing should be performed after any changes.

## 📋 Requirements for Production

- Windows Server (for Office Interop)
- Microsoft Office installed on the server
- Appropriate permissions for file system access
- IIS or Kestrel web server (for web app)

## ⚠️ Important Notes

- **Platform Limitation**: This application requires Windows due to Microsoft.Office.Interop.Word dependency
- **Office Requirement**: Microsoft Word must be installed on the machine running the application
- **File Paths**: Ensure proper permissions for reading sample documents and writing generated files
- **Sample Documents**: McqSample.docx and SaqSample.docx must be present in the Question folder

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## 📄 License

This project is provided as-is for educational and professional use.

## 👥 Authors

- Original Console Application: MehediRumon
- Web Application Conversion: GitHub Copilot

## 🆘 Support

For issues, questions, or suggestions, please open an issue in the GitHub repository.

---

**Note**: The web application provides the same functionality as the console application with a modern, user-friendly interface. We recommend using the web application for most use cases.
