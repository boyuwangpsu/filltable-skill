---
name: fillform-skill
description: Automatically fill Excel application forms (scholarships, talent programs, grants, job applications) by extracting information from personal documents and intelligently generating contextual content. Use when users mention filling forms, application forms, Excel applications, or provide both blank forms and personal materials. Trigger on phrases like "fill this form", "complete this application", "auto-fill Excel", or when user provides application templates with personal documents.
---

# Excel Application Form Filler

Automatically fill Excel-based application forms by extracting information from personal documents and intelligently generating content based on the application context.

## When to Use This Skill

Use this skill when:
- User provides a blank Excel application form and personal information documents
- User asks to "fill an application", "complete a form", "auto-fill Excel"
- User mentions scholarships, talent programs, grants, job applications, or similar application scenarios
- User provides both a template and source materials (Word docs, PDFs, Excel files with personal info)

## Core Capabilities

1. **Information Extraction**: Parse personal documents (Word, Excel, PDF) to extract structured information
2. **Intelligent Mapping**: Match extracted information to form fields based on field names and context
3. **Contextual Generation**: Generate compelling content for subjective fields by researching similar successful applications
4. **Format Preservation**: Maintain original Excel formatting, fonts, and styles
5. **Gap Handling**: Leave fields empty when information is unavailable rather than guessing

## Workflow

### Step 1: Identify Files

Ask the user to clarify which files are:
- **Application form** (the blank Excel template to fill)
- **Personal materials** (documents containing the applicant's information)

Example prompt:
```
I see you have several files. Please confirm:
- Which file is the application form I should fill?
- Which files contain your personal information?
```

### Step 2: Understand the Application Context

Read the application form to understand:
- **Application type**: Scholarship, talent program, grant, job, etc.
- **Key evaluation criteria**: What qualities or achievements matter most
- **Required vs optional fields**: Which fields must be filled
- **Field types**:
  - Factual (name, date of birth, education)
  - Semi-factual (work experience, publications)
  - Subjective (personal statement, research plan, achievements description)

### Step 3: Extract Personal Information

Parse all personal documents to build a structured profile:

```python
personal_info = {
    'basic': {
        'name': '',
        'name_en': '',
        'gender': '',
        'birth_date': '',
        'nationality': '',
        'id_number': '',
        'passport': '',
        'phone': '',
        'email': ''
    },
    'education': [
        {
            'institution': '',
            'institution_en': '',
            'degree': '',
            'major': '',
            'country': '',
            'graduation_date': ''
        }
    ],
    'work_experience': [
        {
            'company': '',
            'company_en': '',
            'position': '',
            'position_en': '',
            'start_date': '',
            'end_date': '',
            'location': ''
        }
    ],
    'achievements': [],
    'skills': [],
    'research_areas': []
}
```

Use pandas for Excel files, python-docx concepts for Word files (or text extraction if docx library unavailable).

### Step 4: Research Similar Applications (for subjective fields)

For fields requiring narrative content (personal statements, research plans, achievement descriptions):

1. **Identify the application scenario** from form title and field labels
2. **Search for successful examples** using web search:
   - Query format: `"{application_type} 成功案例" OR "{application_type} 优秀申请书" OR "{application_type} 范文"`
   - Example: `"青年人才计划 成功案例" OR "青年人才计划 优秀申请书"`
3. **Extract writing patterns**:
   - Tone and style (formal, achievement-focused, humble, etc.)
   - Structure (opening, body, conclusion)
   - Key phrases and terminology
   - Emphasis areas (innovation, impact, leadership, etc.)
4. **Generate contextual content** that:
   - Follows the discovered patterns
   - Highlights the applicant's relevant strengths
   - Uses appropriate terminology for the field
   - Matches the expected length and format

### Step 5: Fill the Form

Use openpyxl to fill the Excel form:

```python
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from copy import copy

wb = load_workbook('application_form.xlsx')

for sheet_name in wb.sheetnames:
    sheet = wb[sheet_name]
    
    # Iterate through cells to find field labels and fill adjacent cells
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value:
                field_label = str(cell.value).strip()
                
                # Match field label to information
                if '姓名' in field_label or 'Name' in field_label:
                    target_cell = sheet.cell(row=cell.row, column=cell.column+1)
                    target_cell.value = personal_info['basic']['name']
                    # Preserve original formatting
                    if cell.font:
                        target_cell.font = copy(cell.font)
                    if cell.alignment:
                        target_cell.alignment = copy(cell.alignment)
                
                # ... continue for other fields

wb.save('filled_application.xlsx')
```

**Critical formatting rules**:
- **Preserve original fonts**: Copy font from template cells
- **Preserve alignment**: Copy alignment settings
- **Preserve cell formats**: Copy number formats for dates, percentages
- **Don't add formulas**: Fill with values, not formulas (unless template has formulas)
- **Respect merged cells**: Check if cells are merged before writing

### Step 6: Handle Missing Information

For fields where information is unavailable:
- **Leave empty**: Don't guess or fabricate
- **Add comment** (optional): Use openpyxl to add a cell comment indicating the field needs manual input
  ```python
  from openpyxl.comments import Comment
  cell.comment = Comment('需要手动填写', 'AI Assistant')
  ```

### Step 7: Validate and Report

After filling:
1. **Count filled vs empty fields** per sheet
2. **List fields that need manual attention**
3. **Report to user**:
   ```
   Application form filled successfully!
   
   Summary:
   - Sheet "基本情况": 15/18 fields filled
   - Sheet "工作经历": 8/10 fields filled
   - Sheet "个人陈述": Generated based on similar talent program applications
   
   Fields needing manual input:
   - Sheet "基本情况", Cell C5: 单位类型 (no matching information found)
   - Sheet "工作经历", Cell D8: 职务级别 (please verify)
   
   Output file: filled_application.xlsx
   ```

## Field Matching Strategies

### Exact Matching
Match field labels to information keys using exact string matching (case-insensitive):
- "姓名" / "Name" → personal_info['basic']['name']
- "出生日期" / "Date of Birth" → personal_info['basic']['birth_date']

### Fuzzy Matching
Use keyword matching for variations:
- "手机" / "联系电话" / "电话" / "Phone" → personal_info['basic']['phone']
- "邮箱" / "电子邮件" / "Email" → personal_info['basic']['email']

### Context-Aware Matching
Consider surrounding cells and sheet names:
- In "教育背景" sheet, "学校" likely means education institution
- In "工作经历" sheet, "单位" likely means employer

### Multi-Cell Fields
Some fields span multiple cells (e.g., work experience table):
- Detect table structures by checking for header rows
- Fill rows sequentially for list-type information

## Content Generation Guidelines

### Factual Fields
- Use exact information from source documents
- Format dates consistently (YYYY-MM-DD or YYYYMMDD as required)
- Translate between Chinese and English as needed

### Semi-Factual Fields (achievements, experience descriptions)
- Expand bullet points into complete sentences if needed
- Quantify achievements when possible (numbers, percentages, scale)
- Use action verbs (led, developed, achieved, improved)

### Subjective Fields (personal statements, research plans)
- **Research first**: Search for successful examples in the same application category
- **Match tone**: Formal for academic/government, slightly warmer for corporate
- **Highlight fit**: Connect applicant's background to program goals
- **Be specific**: Use concrete examples from applicant's experience
- **Appropriate length**: Match typical length for the field (check examples)

## Common Application Types and Search Strategies

| Application Type | Search Query Examples | Key Content Focus |
|-----------------|----------------------|-------------------|
| 人才计划 (Talent Program) | "青年人才计划 申请书", "海外高层次人才 案例" | Innovation, research impact, return plans |
| 奖学金 (Scholarship) | "国家奖学金 申请理由", "研究生奖学金 个人陈述" | Academic excellence, financial need, goals |
| 科研项目 (Research Grant) | "国家自然科学基金 申请书", "科研项目 研究方案" | Research significance, methodology, feasibility |
| 职位申请 (Job Application) | "简历 工作经历描述", "求职信 范文" | Skills match, achievements, career goals |

## Error Handling

### Missing Source Documents
If personal information is insufficient:
```
I found the application form but need more information to fill it completely.
Please provide documents containing:
- Educational background (degree, institution, graduation date)
- Work experience (company, position, dates)
- Contact information (phone, email)
```

### Ambiguous Form Structure
If form structure is unclear:
```
The form structure is complex. I'll fill the fields I can identify clearly.
Please review the output and manually fill:
- [List specific ambiguous sections]
```

### Web Search Failures
If cannot find similar application examples:
```
I couldn't find specific examples for this application type online.
I'll fill factual fields and leave subjective fields empty for you to complete,
or I can generate content based on general application best practices.
Would you like me to proceed with general guidelines?
```

## Technical Notes

### Excel Library: openpyxl
- Use `load_workbook()` to preserve formatting
- Use `data_only=False` to preserve formulas
- Copy cell styles with `copy()` from openpyxl.styles

### Date Formatting
- Parse dates flexibly: "2024-01-15", "20240115", "2024年1月15日"
- Output in form's required format (check existing examples in template)

### Chinese-English Translation
- Keep both versions when available (e.g., institution name and English name)
- Don't auto-translate if not provided (translation may be inaccurate for proper nouns)

### Large Forms
- Process sheet by sheet to manage memory
- Report progress for forms with many sheets

## Example Usage

**User**: "帮我填这个青年人才申报书，我的资料在doc文件夹里"

**Assistant**:
1. Identifies `tables/附件1-2：青年人才申报书.xlsx` as the form
2. Extracts information from `doc/王博宇/` documents
3. Searches for "青年人才计划 优秀申请书" to understand content expectations
4. Fills all sheets with available information
5. Generates research plan and personal statement based on discovered patterns
6. Reports completion with summary of filled/empty fields

## Quality Checklist

Before delivering the filled form:
- [ ] All factual fields filled with accurate information
- [ ] Original formatting preserved (fonts, colors, alignment)
- [ ] Dates in consistent format
- [ ] No fabricated information (empty if unavailable)
- [ ] Subjective content matches application type and tone
- [ ] No formula errors or broken references
- [ ] File saves and opens correctly
- [ ] Summary report provided to user

## Limitations

This skill:
- Cannot fill forms requiring information not in source documents
- Cannot make subjective judgments (e.g., "rate your skill level 1-5")
- Cannot sign or certify applications
- Cannot submit forms (only creates filled file)
- Works best with structured Excel forms (not scanned images or PDFs)

For PDF forms or image-based forms, recommend converting to Excel first or using manual input.
