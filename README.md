# Fillform Skill

Automatically fill Excel application forms by extracting information from personal documents and intelligently generating contextual content.

## Features

- **Information Extraction**: Parse personal documents (Word, Excel, PDF) to extract structured information
- **Intelligent Mapping**: Match extracted information to form fields based on field names and context
- **Contextual Generation**: Generate compelling content for subjective fields by researching similar successful applications
- **Format Preservation**: Maintain original Excel formatting, fonts, and styles
- **Gap Handling**: Leave fields empty when information is unavailable rather than guessing

## Supported Application Types

- Talent programs (人才计划)
- Scholarships (奖学金)
- Research grants (科研项目)
- Job applications (职位申请)

## Usage

Trigger this skill by saying:
- "帮我填这个申请表"
- "Fill this application form"
- "Auto-fill this Excel"
- Or provide both a blank form and personal documents

## How It Works

1. **Identify Files**: Clarify which file is the application form and which contain personal information
2. **Understand Context**: Analyze the application type and key evaluation criteria
3. **Extract Information**: Parse all personal documents to build a structured profile
4. **Research Examples**: For subjective fields, search for successful application examples
5. **Fill Form**: Use openpyxl to fill the Excel form while preserving formatting
6. **Validate**: Report what was filled and what needs manual attention

## Example

```
User: 帮我填这个青年人才申报书，申请表在tables文件夹里，我的个人资料都在doc/王博宇文件夹里。