# Deployment Guide - Question Generator Web Application

This guide provides instructions for deploying the Question Generator Web Application to various hosting environments.

## ⚠️ Important Prerequisites

**Critical Requirements:**
- Windows Server environment (Linux/macOS not supported)
- Microsoft Office (Word) must be installed on the server
- .NET 8.0 Runtime or SDK
- Appropriate file system permissions

**Note on Containerization:**
Due to the Microsoft.Office.Interop.Word dependency, this application **cannot** be containerized with Docker or deployed to Linux-based hosting platforms. It requires a Windows environment with Microsoft Office installed.

## Deployment Options

### Option 1: Windows Server with IIS

This is the recommended production deployment method.

#### Prerequisites
1. Windows Server 2016 or later
2. IIS 10 or later with ASP.NET Core Hosting Bundle
3. Microsoft Office (Word) installed
4. .NET 8.0 Runtime

#### Steps

1. **Install .NET 8.0 Hosting Bundle**
   ```
   Download from: https://dotnet.microsoft.com/download/dotnet/8.0
   Install: dotnet-hosting-8.0.x-win.exe
   ```

2. **Publish the Application**
   ```bash
   cd QuestionGeneratorWebApp
   dotnet publish -c Release -o ./publish
   ```

3. **Copy Published Files to Server**
   - Copy the contents of `./publish` folder to `C:\inetpub\wwwroot\QuestionGenerator`

4. **Ensure Sample Files are Present**
   - Verify that `Question/McqSample.docx` and `Question/SaqSample.docx` are in the deployment folder

5. **Configure IIS**
   - Open IIS Manager
   - Create a new Application Pool:
     - Name: QuestionGeneratorPool
     - .NET CLR Version: No Managed Code
     - Managed Pipeline Mode: Integrated
   - Create a new Website:
     - Site name: QuestionGenerator
     - Physical path: `C:\inetpub\wwwroot\QuestionGenerator`
     - Application Pool: QuestionGeneratorPool
     - Binding: http, port 80 (or your preferred port)

6. **Set Permissions**
   ```powershell
   # Grant IIS_IUSRS permissions to the application folder
   icacls "C:\inetpub\wwwroot\QuestionGenerator" /grant "IIS_IUSRS:(OI)(CI)F" /T
   ```

7. **Configure DCOM for Office Interop**
   
   This is critical for Office Interop to work in IIS:
   
   a. Open Component Services (dcomcnfg)
   b. Navigate to: Component Services → Computers → My Computer → DCOM Config
   c. Find "Microsoft Word 97-2003 Document" or "Microsoft Word Application"
   d. Right-click → Properties
   e. Identity tab: Select "The interactive user"
   f. Security tab: Configure Launch and Activation Permissions for IIS_IUSRS

8. **Restart IIS**
   ```powershell
   iisreset
   ```

9. **Test the Application**
   - Navigate to: http://yourserver/ or http://yourserver:port
   - Test all four features to ensure Office Interop is working

### Option 2: Windows Server with Kestrel (Self-Hosted)

For development or internal use without IIS.

#### Steps

1. **Publish the Application**
   ```bash
   cd QuestionGeneratorWebApp
   dotnet publish -c Release -o ./publish
   ```

2. **Copy to Server**
   - Copy `./publish` folder to server (e.g., `C:\Apps\QuestionGenerator`)

3. **Run as Windows Service (Optional)**
   
   Create a Windows Service using NSSM or sc.exe:
   
   ```powershell
   # Using sc.exe
   sc.exe create QuestionGeneratorService binPath= "C:\Apps\QuestionGenerator\QuestionGeneratorWebApp.exe"
   sc.exe start QuestionGeneratorService
   ```

4. **Run Directly (Development)**
   ```bash
   cd C:\Apps\QuestionGenerator
   QuestionGeneratorWebApp.exe
   ```

5. **Configure Firewall**
   ```powershell
   New-NetFirewallRule -DisplayName "Question Generator Web App" -Direction Inbound -LocalPort 5000 -Protocol TCP -Action Allow
   ```

### Option 3: Azure App Service (Windows)

Azure App Service with Windows hosting can support this application.

#### Prerequisites
- Azure subscription
- Azure App Service Plan (Windows-based)

#### Steps

1. **Create App Service**
   - OS: Windows
   - Runtime: .NET 8
   - Region: Choose closest to users

2. **Configure Application Settings**
   - In Azure Portal → App Service → Configuration
   - Add any custom settings if needed

3. **Deploy via Visual Studio**
   - Right-click project → Publish
   - Select Azure → Azure App Service (Windows)
   - Sign in and select your App Service
   - Publish

4. **Deploy via Azure CLI**
   ```bash
   # Publish locally first
   dotnet publish -c Release -o ./publish
   
   # Create a zip file
   cd publish
   Compress-Archive -Path * -DestinationPath ../deploy.zip
   
   # Deploy to Azure
   az webapp deployment source config-zip --resource-group MyResourceGroup --name MyAppName --src ../deploy.zip
   ```

5. **Important: Install Office on Azure VM**
   - Azure App Service does NOT support Office Interop by default
   - You'll need to use Azure Virtual Machine with Windows and Office installed instead

### Option 4: Azure Virtual Machine

This is the most reliable option for production.

#### Steps

1. **Create Windows VM**
   - Image: Windows Server 2022
   - Size: Standard B2s or larger
   - Configure networking (allow HTTP/HTTPS)

2. **Install Prerequisites on VM**
   ```powershell
   # Install .NET 8.0 Runtime
   # Install Microsoft Office
   # Install IIS (optional, or run with Kestrel)
   ```

3. **Deploy Application**
   - Copy published files to VM
   - Follow IIS or Kestrel deployment steps above

4. **Configure Network Security Group**
   - Allow inbound traffic on port 80/443

## Security Considerations

### 1. HTTPS Configuration
Always use HTTPS in production:

```json
// appsettings.json
{
  "Kestrel": {
    "Endpoints": {
      "Https": {
        "Url": "https://*:443",
        "Certificate": {
          "Path": "path/to/certificate.pfx",
          "Password": "certificate-password"
        }
      }
    }
  }
}
```

### 2. File Upload Size Limits
Configure in `appsettings.json`:

```json
{
  "Kestrel": {
    "Limits": {
      "MaxRequestBodySize": 52428800  // 50MB
    }
  }
}
```

### 3. CORS Configuration
If accessed from different domains, configure CORS appropriately in `Program.cs`.

### 4. Office Interop Security
- Run the application with minimum necessary permissions
- Configure DCOM security carefully
- Consider isolating Office operations in a separate process/service

## Performance Optimization

### 1. Office Interop Performance
- Office operations are slow and resource-intensive
- Consider implementing a queue for document processing
- Limit concurrent Office operations

### 2. Application Pool Settings (IIS)
- Set reasonable idle timeout
- Configure recycling based on memory usage
- Monitor application pool health

### 3. Caching
- Cache static files (wwwroot)
- Consider caching generated documents temporarily

## Monitoring and Logging

### 1. Application Insights (Azure)
Add Application Insights for monitoring:

```bash
dotnet add package Microsoft.ApplicationInsights.AspNetCore
```

### 2. Log Files
Check logs in:
- IIS: `C:\inetpub\logs\LogFiles`
- Application: Configure in `appsettings.json`

### 3. Event Viewer
Monitor Windows Event Viewer for Office Interop errors.

## Troubleshooting

> **📖 For comprehensive troubleshooting, see [QuestionGeneratorWebApp/TROUBLESHOOTING.md](QuestionGeneratorWebApp/TROUBLESHOOTING.md)**

### Issue: "Could not load file or assembly 'office'"
This is the most common deployment issue. See detailed solutions in TROUBLESHOOTING.md.

**Quick fix:**
1. Ensure Microsoft Office is installed on the server
2. Install Office Primary Interop Assemblies
3. Run: `dotnet clean && dotnet build` in the application directory
4. Configure DCOM permissions (see TROUBLESHOOTING.md)

### Issue: Office Interop Fails in IIS
**Solution:**
1. Configure DCOM permissions for Microsoft Word
2. Ensure IIS Application Pool identity has permissions
3. Run Application Pool under an interactive user account (development only)
4. See TROUBLESHOOTING.md for detailed DCOM configuration steps

### Issue: Permission Denied for Generated Files
**Solution:**
1. Grant write permissions to IIS_IUSRS on Generated and Uploads folders
2. Check application pool identity permissions

### Issue: Sample Documents Not Found
**Solution:**
1. Ensure Question folder is included in deployment
2. Check that .docx files are copied to output directory
3. Verify paths in code match deployment structure

### Issue: High Memory Usage
**Solution:**
1. Office processes may not be properly released
2. Ensure proper disposal of COM objects
3. Implement process recycling for long-running applications

## Backup and Maintenance

### Regular Maintenance Tasks
1. Monitor disk space (generated documents accumulate)
2. Clean up old generated documents periodically
3. Update .NET runtime and security patches
4. Update Microsoft Office

### Backup Strategy
- Backup sample documents (Question folder)
- Backup configuration files
- Consider backing up recent generated documents

## Scaling Considerations

### Horizontal Scaling
- **NOT RECOMMENDED** due to Office Interop stateful nature
- Each server needs Microsoft Office license
- File storage becomes complex (consider shared network storage)

### Vertical Scaling
- **RECOMMENDED** approach
- Increase CPU and RAM on single server
- Implement queuing for document generation requests

---

**Need Help?**
For deployment issues, please open an issue in the GitHub repository with:
- Deployment environment details
- Error messages from Event Viewer
- IIS/Application logs
- Steps to reproduce the issue
