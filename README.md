# Certificate Generator Tool

A powerful, user-friendly desktop application for automatically generating personalized certificates in bulk from Excel data. Perfect for educational institutions, events, workshops, and organizations that need to create professional certificates quickly and efficiently.

![Certificate Generator](https://img.shields.io/badge/Python-3.6%2B-blue) ![License](https://img.shields.io/badge/License-MIT-green) ![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Linux%20%7C%20MacOS-lightgrey)

## ✨ Features

### 🎯 Core Functionality
- **Bulk Certificate Generation**: Create hundreds of certificates from Excel data in minutes
- **Dual Format Export**: Generate both PNG and PDF certificates simultaneously
- **Live Preview**: See exactly how certificates will look before generating
- **Smart Text Fitting**: Automatically adjusts font sizes to fit text perfectly
- **Customizable Templates**: Use any image as a certificate template

### 🎨 Design & Customization
- **Flexible Text Positioning**: Precise control over name and college placement
- **Font Customization**: Support for regular and bold fonts with adjustable sizes
- **Responsive Layout**: Adapts to different screen sizes with scrollable interface
- **Real-time Updates**: Instant preview updates when changing settings

### ⚡ User Experience
- **Intuitive GUI**: No coding required - completely point-and-click
- **Test Mode**: Generate single test certificates to verify settings
- **Comprehensive Logging**: Detailed progress tracking and error reporting
- **Batch Processing**: Non-blocking UI during certificate generation

## 🚀 Quick Start

### Prerequisites
- Python 3.6 or higher
- Required packages: `Pillow`, `pandas`, `openpyxl`

### Installation

1. **Clone or download the project files**
   ```bash
   git clone https://github.com/pugazh342/Bulk-Certificate-Maker.git
   cd certificate-generator
   ```

2. **Install required packages**
   ```bash
   pip install pillow pandas openpyxl
   ```

3. **Run the application**
   ```bash
   python certificate_generator_tool.py
   ```

### One-Click Setup (Windows)
For Windows users, we provide a batch file that automatically installs dependencies and launches the application:
```bash
setup_and_run.bat
```

## 📋 Usage Guide

### Step 1: Prepare Your Files

**Certificate Template:**
- Format: JPG, PNG, BMP, or TIFF
- Recommended: High-resolution image (300 DPI for print quality)
- Template should have placeholder areas for dynamic text

**Excel Data File:**
- Required columns: `NAME` and `COLLEGE NAME`
- First row should be headers
- Supported formats: .xlsx or .xls

**Example Excel Structure:**
| NAME | COLLEGE NAME | MOBILE NUMBER | Email address |
|------|-------------|---------------|---------------|
| John Doe | University of Example | 1234567890 | john@example.com |
| Jane Smith | Sample College | 0987654321 | jane@example.com |

### Step 2: Configure Settings

1. **Load Template**: Select your certificate background image
2. **Load Excel Data**: Choose your student data file
3. **Set Output Directory**: Where certificates will be saved
4. **Adjust Text Positions**: Use the live preview to perfect placement
5. **Configure Fonts**: Choose fonts and sizes for names and colleges

### Step 3: Generate Certificates

1. **Test First**: Use "Test One Certificate" to verify settings
2. **Generate All**: Click "Generate Certificates" for bulk processing
3. **Monitor Progress**: Watch real-time logs in the bottom panel

## 🛠️ Configuration Options

### Text Positioning
Format: `Left, Top, Right, Bottom` (in pixels)
- **Name Box**: Position for student names (centered)
- **College Box**: Position for institution names (left-aligned)

### Font Settings
- **Regular Font**: For college/university names
- **Bold Font**: For student names (recommended for emphasis)
- **Font Sizes**: Adjustable min/max sizes for optimal text fitting

### Export Options
- **PNG Export**: Always enabled, high-quality images
- **PDF Export**: Optional, print-ready documents

## 📁 File Structure

```
certificate-generator/
├── certificate_generator_tool.py  # Main application
├── setup_and_run.bat             # Windows auto-setup
├── requirements.txt              # Python dependencies
├── templates/                    # Certificate templates
│   ├── certificate_template.jpg
│   └── custom_design.png
├── data/                         # Excel data files
│   ├── students.xlsx
│   └── participants.xls
├── output_certs/                 # Generated certificates
│   ├── Certificate_John_Doe.png
│   ├── Certificate_John_Doe.pdf
│   └── ...
└── fonts/                       # Custom fonts (optional)
    ├── arial.ttf
    └── arialbd.ttf
```

## 🎨 Customization Tips

### Optimal Text Positioning
- Use the live preview to fine-tune positions
- Test with longest names and college names in your dataset
- Ensure text doesn't overlap with template design elements

### Font Selection
- Use bold fonts for names to make them stand out
- Ensure fonts support all required characters (international names)
- Test readability at different sizes

### Template Design
- Leave sufficient blank space for dynamic text
- Use high-contrast colors for text areas
- Maintain 300 DPI for print-quality certificates

## 🔧 Troubleshooting

### Common Issues

**Text Not Appearing in Preview**
- Check font file paths are correct
- Verify position coordinates are within image bounds
- Ensure font files are not corrupted

**Certificate Generation Fails**
- Verify Excel file format and column names
- Check that template image is accessible
- Ensure output directory has write permissions

**Poor Text Quality**
- Use higher resolution template images
- Adjust font size ranges for better readability
- Consider using vector-based templates

### Performance Tips
- For 1000+ certificates, consider running in batches
- Close other memory-intensive applications
- Use SSD storage for faster file operations

## 📊 Supported Workflows

### Educational Institutions
- Degree certificates
- Course completion certificates
- Workshop participation certificates
- Award certificates

### Corporate Use
- Employee training completion
- Conference participation
- Achievement awards
- Professional certification

### Events & Workshops
- Hackathon participation
- Seminar attendance
- Competition winners
- Volunteer recognition

## 🤝 Contributing

We welcome contributions! Please feel free to submit pull requests, report bugs, or suggest new features.

### Development Setup
1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

### Reporting Issues
When reporting issues, please include:
- Python version
- Operating system
- Error messages from the log
- Steps to reproduce the issue

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- Built with Python and Tkinter
- Uses Pillow for image processing
- Pandas for Excel data handling
- OpenPyXL for Excel file operations

## 📞 Support

For support and questions:
1. Check the troubleshooting section above
2. Review closed GitHub issues
3. Create a new issue with detailed information

---

**Happy Certificate Generating! 🎓✨**

*Generate professional certificates in bulk with ease and precision.*
