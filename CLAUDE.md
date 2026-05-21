# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

CosMic is a Java-based document generation tool that processes COSMIC (Common Software Measurement International Consortium) workload data from Excel files and generates formatted Word documents with PlantUML sequence diagrams.

## Build Commands

```bash
# Compile the project
mvn compile

# Package as JAR (if configured)
mvn package

# Clean build artifacts
mvn clean
```

## Main Entry Points

| Class | Purpose |
|-------|---------|
| `CosmicGenerate` | Reads Excel workload data → generates Word documents with sequence diagrams |
| `ExcelProcessor` | Reads COSMIC base data → processes and generates structured Excel output |

## Data Flow Architecture

```
cosinput/ (Excel files)
    ↓
[ExcelProcessor] → cosoutput/ (processed Excel)
    ↓
[CosmicGenerate] → Word documents + PNG sequence diagrams
    ↓
cosoutput/ (Word documents)
png/ (generated PlantUML diagrams)
```

## Key Libraries

- **Apache POI 5.2.3** - Excel (.xlsx) and Word (.docx) document processing
- **PlantUML 1.2023.10** - Sequence diagram image generation
- **Log4j2 2.17.2** - Logging framework

## Data Directory Structure

| Directory | Purpose |
|-----------|---------|
| `cosinput/` | Input Excel files (COSMIC workload tables, format templates) |
| `cosoutput/` | Generated Word documents and processed Excel files |
| `png/` | Generated PlantUML sequence diagram images |

## Core Processing Logic

### ExcelProcessor (Row Splitting)
- Reads COSMIC base data from Excel
- Splits rows based on `拆分类型` (split type): 查询, 受理, 配置
- Uses template models (queryModel, acceptModel, configModel) with placeholder replacement
- Writes processed data to output Excel

### CosmicGenerate (Document Generation)
- Reads processed Excel (3rd sheet, row 5+)
- Extracts hierarchical data: 一级/二级/三级模块
- Generates PlantUML sequence diagrams based on:
  - Data movement type (E=Entry, R=Read, W=Write, X=Exit)
  - Sub-process descriptions and data attributes
- Creates Word documents with styled paragraphs (Level 2-6 headings)
- Template-based styling via `format_bak.docx`

### PlantUML Generation Patterns
```
E (Entry)   → 用户 → A: input
R (Read)    → A → B: read → B --> A: return
W (Write)   → A → B: write → B --> A: return
X (Exit)    → A → 用户: result
```

## Configuration (Inline in Java)

CosmicGenerate.java contains hardcoded configuration:
```java
String wordName = "2026-2026V3.0";
String excelFilePath = "cosinput/COSMIC工作量拆分表"+wordName+".xlsx";
String wordFilePath = "cosoutput/COSMIC功能需求内容"+wordName+".docx";
```

ParaStyle objects define paragraph formatting (color, bold, size, fontFamily) for different heading levels.

## File Dependencies

- Input: `cosinput/COSMIC工作量拆分表{wordName}.xlsx`
- Template: `cosinput/format_bak.docx`
- Output: `cosoutput/COSMIC功能需求内容{wordName}.docx`
