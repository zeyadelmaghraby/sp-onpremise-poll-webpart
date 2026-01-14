# SharePoint On-Premises Poll Solution

A fully compatible poll solution for **SharePoint On-Premises 2019** and **SharePoint Subscription Edition (SE)**.

## 🎯 Features

- ✅ **SharePoint REST API** - No Graph API or Azure dependencies
- ✅ **Bilingual Support** - English and Arabic with RTL/LTR layouts
- ✅ **Configurable UI** - All text and themes are customizable
- ✅ **Responsive Design** - Works on all device sizes
- ✅ **Security Best Practices** - Uses `_spPageContextInfo` and relative URLs
- ✅ **Multiple Deployment Options** - Script Editor, Content Editor, or custom pages
- ✅ **No Build Pipeline Required** - Pure HTML, CSS, and JavaScript

## 📁 Solution Structure

```
sp-onprem-poll/
├── css/
│   └── poll.css              # Custom styles with Tailwind utilities
├── js/
│   ├── config.js             # Configuration and settings
│   ├── pollService.js        # SharePoint REST API service
│   ├── components.js         # UI components
│   └── pollApp.js            # Main application
├── templates/
│   ├── script-editor-snippet.html    # For Script Editor Web Part
│   ├── content-editor-snippet.html   # For Content Editor Web Part
│   └── arabic-rtl-example.html       # Arabic RTL configuration
├── scripts/
│   ├── Create-PollLists.ps1  # PowerShell list provisioning
│   └── Deploy-PollAssets.ps1 # PowerShell asset deployment
├── index.html                # Standalone preview page
└── README.md                 # This file
```

## 🚀 Quick Start

### Step 1: Create SharePoint Lists

Run the PowerShell script to create the required lists:

```powershell
# For SharePoint 2019
Install-Module SharePointPnPPowerShell2019 -AllowClobber

# For SharePoint SE
Install-Module PnP.PowerShell -AllowClobber

# Run the provisioning script
.\scripts\Create-PollLists.ps1 -SiteUrl "https://your-sharepoint/sites/yoursite"
```

Or create the lists manually:

#### Poll Questions List
| Field Name | Type | Required |
|------------|------|----------|
| Question | Multi-line Text | Yes |
| Option1 | Single Line Text | Yes |
| Option2 | Single Line Text | Yes |
| Option3 | Single Line Text | No |
| Option4 | Single Line Text | No |
| IsQuestionActive | Yes/No | No (Default: Yes) |

#### Poll Answers List
| Field Name | Type | Required |
|------------|------|----------|
| Title | Single Line Text | Yes (Question ID) |
| UserEmail | Single Line Text | Yes |
| Option | Choice (Option1-4) | Yes |

### Step 2: Upload Assets

1. Go to **Site Assets** library (or create one)
2. Create a folder named `SPPoll`
3. Upload the following structure:
   ```
   SPPoll/
   ├── js/
   │   ├── config.js
   │   ├── pollService.js
   │   ├── components.js
   │   └── pollApp.js
   └── css/
       └── poll.css
   ```

Or use the deployment script:

```powershell
.\scripts\Deploy-PollAssets.ps1 -SiteUrl "https://your-sharepoint/sites/yoursite" -SourcePath ".\sp-onprem-poll"
```

### Step 3: Add to Page

#### Option A: Script Editor Web Part

1. Edit your SharePoint page
2. Add a **Script Editor Web Part**
3. Click "Edit Snippet"
4. Paste the content from `templates/script-editor-snippet.html`
5. Update the asset paths to match your library location

#### Option B: Content Editor Web Part

1. Upload `templates/content-editor-snippet.html` to your document library
2. Add a **Content Editor Web Part** to your page
3. Set the **Content Link** to point to the uploaded HTML file

## ⚙️ Configuration

### Basic Configuration

```javascript
SPPoll.App.init({
    containerId: 'sp-poll-container',
    language: 'en',                    // 'en' or 'ar'
    showLanguageToggle: true           // Show language switcher
});
```

### Custom Text Configuration

```javascript
SPPoll.App.init({
    containerId: 'sp-poll-container',
    language: 'en',
    customTexts: {
        webPartTitle: { 
            en: 'Employee Survey', 
            ar: 'استطلاع الموظفين' 
        },
        submitButtonText: { 
            en: 'Cast Vote', 
            ar: 'أدلِ بصوتك' 
        },
        thankYouMessage: {
            en: 'Thanks for participating!',
            ar: 'شكراً لمشاركتك!'
        }
    }
});
```

### Custom Theme Configuration

```javascript
SPPoll.App.init({
    containerId: 'sp-poll-container',
    customTheme: {
        primaryColor: '#0078d4',
        chartColors: ['#0078d4', '#28a745', '#ffc107', '#dc3545']
    }
});
```

### Arabic RTL Mode

```javascript
SPPoll.App.init({
    containerId: 'sp-poll-container',
    language: 'ar',  // This automatically enables RTL
    showLanguageToggle: true
});
```

## 📋 API Reference

### SPPoll.App

| Method | Description |
|--------|-------------|
| `init(options)` | Initialize the poll application |
| `destroy()` | Remove the poll and clean up |
| `refresh()` | Reload poll data |
| `setLanguage(lang)` | Change language ('en' or 'ar') |
| `getState()` | Get current application state |

### SPPoll Configuration

| Setting | Default | Description |
|---------|---------|-------------|
| `containerId` | 'sp-poll-container' | Target element ID |
| `language` | 'en' | Default language |
| `showLanguageToggle` | true | Show language switcher |
| `enableAnimations` | true | Enable UI animations |
| `autoRefreshInterval` | 0 | Auto-refresh in ms (0 = disabled) |

### SPPoll.PollService

| Method | Description |
|--------|-------------|
| `getActiveQuestions(limit)` | Get active poll questions |
| `getAnswers(questionId)` | Get answer statistics |
| `submitVote(questionId, option)` | Submit a vote |
| `checkUserPermissions()` | Check if user can vote |

## 🔒 Security Considerations

- Uses `_spPageContextInfo` for context (no hardcoded URLs)
- Respects SharePoint user permissions
- Validates user hasn't voted before
- Uses SharePoint Request Digest for POST operations
- No external API calls or Azure dependencies

## 🌐 Browser Compatibility

- Internet Explorer 11 (SharePoint 2019)
- Microsoft Edge
- Google Chrome
- Mozilla Firefox
- Safari

## 📝 Customizing List URLs

If your lists have different names, update `config.js`:

```javascript
SPPoll.ListConfig = {
    questionsListUrl: '/Lists/YourPollQuestions',
    answersListUrl: '/Lists/YourPollAnswers',
    // ... field mappings
};
```

## 🐛 Troubleshooting

### Poll Not Loading

1. Check browser console for errors
2. Verify `_spPageContextInfo` is available
3. Ensure lists exist and have correct fields
4. Check user has at least Read permission

### Cannot Submit Vote

1. Verify user has Contribute permission on Answers list
2. Check if user has already voted
3. Verify Request Digest is valid

### RTL Not Working

1. Ensure language is set to 'ar'
2. Check if CSS file is loaded correctly
3. Verify container has `dir="rtl"` attribute

## 📄 License

MIT License - Feel free to use and modify for your organization.

---

**Version:** 1.0.0  
**Compatible with:** SharePoint On-Premises 2019, SharePoint Subscription Edition
