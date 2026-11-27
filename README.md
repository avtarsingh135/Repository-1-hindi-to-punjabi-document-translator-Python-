# 👋 Hi, I'm Avtar Singh

### ERP Documentation | Python Automation | AI-Assisted Problem Solving

I am interested in using technology to solve practical business problems, improve operational efficiency and make ERP systems more accessible. I enjoy learning new tools and applying them to real-world assignments involving technical documentation, regional language localization and automation.

---

## 🚀 Featured Project: Hindi to Punjabi ERP User Manual Translation

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white)
![ChatGPT](https://img.shields.io/badge/AI_Assisted-ChatGPT-412991)
![DOCX](https://img.shields.io/badge/Document-Word-2B579A?logo=microsoftword&logoColor=white)
![Status](https://img.shields.io/badge/Project-Completed-success)

### Project overview

I successfully translated a comprehensive **24-chapter ePACS ERP User Manual from Hindi into Punjabi (Gurmukhi)** using Python and ChatGPT-assisted development. The purpose was to make ERP documentation easier to understand for Punjabi-speaking users, particularly those working with Primary Agricultural Credit Societies (PACS).

This project was also an important milestone in my Python learning journey. Starting with limited knowledge of Python, I learned to install and configure the environment, use external libraries, execute scripts, diagnose errors and verify the final output.

### Project objectives

- Automate the translation of the entire Hindi Word manual into Punjabi.
- Retain the original document structure, screenshots, images, tables and numbering as far as possible.
- Use consistent ERP, banking and accounting terminology.
- Retain English UI terms in parentheses where useful and use English digits for numbering.
- Generate an editable Punjabi Word document for review and use.

### Technology stack

| Technology | Purpose |
| --- | --- |
| Python | Translation workflow and automation |
| ChatGPT | Script development assistance, learning and troubleshooting |
| python-docx | Reading and modifying Word documents |
| deep-translator | Hindi-to-Punjabi translation through Google Translate |
| tqdm | Translation progress monitoring |
| zipfile and ElementTree | Processing accessible WordprocessingML XML text nodes |
| requests | HTTP dependency used in the translation environment |
| Microsoft Word | Final review, font formatting and clickable Table of Contents |
| Windows PowerShell | Installing dependencies and executing Python scripts |

### Workflow

```mermaid
flowchart TD
    A[Hindi ERP Word manual] --> B[Read DOCX content using Python]
    B --> C[Translate paragraphs and tables]
    C --> D[Process headers, footers and accessible XML text]
    D --> E[Save Punjabi Word document]
    E --> F[Review translation, images and formatting]
    F --> G[Update clickable Table of Contents in Word]
    G --> H[Completed Punjabi ERP User Manual]
    C --> I[Progress, retries and error logs]
    D --> I
```

### Key features of the documented approach

- Automated Hindi (`hi`) to Punjabi (`pa`) translation.
- Processing of body paragraphs, table cells, headers and footers.
- XML-based processing of accessible text in shapes and text boxes.
- Progress bars, timestamped logs, retry attempts and text chunking.
- Separate output document to avoid overwriting the Hindi source.
- Punjabi font configuration and post-translation formatting review.
- Retention of screenshots and icons as a design objective, without translating text embedded in images.

### How the translation was performed

The following commands reflect the documented robust-script workflow. The actual script must be obtained or added separately before running them.

**1. Install the required Python libraries**

```powershell
python -m pip install python-docx deep-translator tqdm requests
```

**2. Prepare the working folder**

```text
ERP_Translation/
├── ePACS ERP User Manual Hindi.docx       # Authorized local input
└── translate_to_punjabi_robust.py         # Translation script
```

**3. Execute the translation script**

```powershell
python translate_to_punjabi_robust.py
```

**4. Review the generated files**

```text
ePACS ERP User Manual Punjabi.docx
translate_log.txt
```

Open the translated document in Microsoft Word and check the language, technical terminology, numbering, images, tables, font rendering and page layout. Update the Table of Contents after final formatting.

### Translation terminology examples

| Hindi | Punjabi | English reference |
| --- | --- | --- |
| ऋण | ਕਰਜ਼ਾ | Loan |
| सदस्यता | ਮੈਂਬਰਸ਼ਿਪ | Membership |
| जमा | ਜਮ੍ਹਾਂ | Deposit |
| खाता | ਖਾਤਾ | Account |
| ब्याज | ਵਿਆਜ | Interest |
| भुगतान | ਭੁਗਤਾਨ | Payment |
| रिपोर्ट | ਰਿਪੋਰਟ | Report |

These are illustrative terminology examples, not excerpts verified against the final manual.

### Challenges and solutions

| Challenge | Approach |
| --- | --- |
| Large, structured ERP manual | Automated document processing instead of translating each page manually |
| Python and pip not recognized | Learned Python installation, PATH configuration and command-line execution |
| Missing dependencies | Installed and checked the required Python packages |
| Legacy translator compatibility issues in the earlier PDF experiment | Switched from the older googletrans approach to deep-translator |
| Network or translation failures | Added retries, chunking, logging and original-text fallback in the robust script design |
| Complex Word text containers | Explored WordprocessingML XML processing beyond ordinary paragraphs |
| Document navigation | Created a clickable Table of Contents in Microsoft Word |

### Project outcome

- Completed the Hindi-to-Punjabi ERP manual translation.
- Manually reviewed the complete translated output and found the result excellent.
- Completed the clickable Table of Contents in Microsoft Word.
- Gained practical experience in AI-assisted development, Python automation and technical troubleshooting.
- Established a reusable starting point for future document-localization projects.

### Technical considerations

Machine translation requires human review, especially for financial and ERP terminology. The documented scripts are not guaranteed to preserve every inline image, text style, field, shape or page break: replacing entire paragraph text can remove run-level content, and translated text can change pagination. Failed translation requests may leave original text in the output. Review logs and compare the source and output before distribution. Unicode Gurmukhi fonts such as Raavi are suitable for Unicode text; legacy fonts such as Asees and AnmolLipi may require encoding conversion rather than a simple font change.

---

## 🛠️ Skills and learning areas

- ERP documentation and regional language localization
- Python scripting and document automation
- AI-assisted development and prompt writing
- Word document structure and XML processing
- Dependency management and technical troubleshooting
- Document quality review and validation

## 🌱 Future learning goals

- Automated PDF-to-Word translation and layout preservation
- Translation caching, checkpointing and terminology glossaries
- Automated document comparison and quality checks
- Excel-based ERP reporting and data analysis
- Python-based business process automation

## 🔐 Confidentiality and responsible use

This profile documents the project methodology and learning experience. Original and translated ERP manuals, proprietary screenshots, confidential business data and internal conversation records should not be published without authorization from their respective owners. The documented translation workflow sends text to an external translation service; use it only with approved data and in accordance with applicable organizational policies.

## 🙏 Acknowledgements

I used ChatGPT as a learning and development assistant to understand Python, develop and refine scripts, resolve technical issues and complete this practical assignment. I executed the workflow and reviewed the translated output myself. I also acknowledge the Python open-source ecosystem and the translation service used by deep-translator.

---

*Learning continuously, applying technology practically, and turning business challenges into automation opportunities.*
