use tauri::{AppHandle, Manager};
use std::path::PathBuf;
use anyhow::{anyhow, Result};
use umya_spreadsheet::*;
use regex::Regex;
use tracing::{info, error, warn};
use std::time::{SystemTime, Duration};

/// Exports a meeting summary (Markdown) to the professional Excel template
pub async fn export_mom_to_excel(
    app: &AppHandle,
    markdown: &str,
    _meeting_id: &str
) -> Result<PathBuf> {
    info!("Starting Excel export for T&D Plant MoM");

    // 1. Resolve template path from resources
    let template_rel_path = std::path::Path::new("templates").join("MoM Format_T&D Plant.xlsx");
    let resource_path = crate::utils::resolve_resource_path(app, template_rel_path.to_str().unwrap())
        .ok_or_else(|| anyhow!("Failed to resolve resource directory"))?;

    if !resource_path.exists() {
        return Err(anyhow!("Excel template not found at {:?}", resource_path));
    }

    // 2. Load the template
    let mut spreadsheet = reader::xlsx::read(&resource_path)
        .map_err(|e| anyhow!("Failed to read Excel template: {}", e))?;

    let sheet = spreadsheet.get_sheet_mut(&0)
        .ok_or_else(|| anyhow!("Template has no sheets"))?;

    // 3. Parse Markdown sections with fuzzy matching
    let sections = parse_markdown_sections(markdown);
    
    // 4. Map Normalized Sections to Excel Cells
    // Header Info (Title/Date/etc)
    if let Some(info) = sections.get("INFO") {
        sheet.get_cell_mut("C5").set_value(info);
    }
    
    // Attendees
    if let Some(attendees) = sections.get("ATTENDEES") {
        sheet.get_cell_mut("C7").set_value(attendees);
    }
    
    // Absent
    if let Some(absent) = sections.get("ABSENT") {
        sheet.get_cell_mut("C8").set_value(absent);
    }

    // Discussion Highlights
    if let Some(highlights) = sections.get("HIGHLIGHTS") {
        sheet.get_cell_mut("C9").set_value(highlights);
    }

    // Next Meeting
    if let Some(next_mtg) = sections.get("NEXT_MEETING") {
        sheet.get_cell_mut("C11").set_value(next_mtg);
    }

    // 5. Action Items Table (Dynamic rows)
    if let Some(action_items) = sections.get("ACTION_ITEMS") {
        fill_action_items_table(sheet, action_items, 15); // Start at Row 15
    }

    // 6. Save to a temporary file or return for the user to save
    let temp_dir = std::env::temp_dir();
    let output_path = temp_dir.join(format!("MoM_TD_Plant_{}.xlsx", uuid::Uuid::new_v4()));
    
    writer::xlsx::write(&spreadsheet, &output_path)
        .map_err(|e| anyhow!("Failed to write Excel output: {}", e))?;

    info!("Excel MoM generated successfully at {:?}", output_path);
    Ok(output_path)
}

/// Simple parser to extract sections from Markdown headings with fuzzy normalization
fn parse_markdown_sections(markdown: &str) -> std::collections::HashMap<String, String> {
    let mut sections = std::collections::HashMap::new();
    let re = Regex::new(r"(?m)^#+\s+(.+)$").unwrap();
    
    let mut current_section = String::new();
    let mut current_content = Vec::new();

    for line in markdown.lines() {
        if let Some(cap) = re.captures(line) {
            // Save previous section
            if !current_section.is_empty() {
                let normalized_name = normalize_section_name(&current_section);
                sections.insert(normalized_name, current_content.join("\n").trim().to_string());
            }
            current_section = cap[1].trim().to_string();
            current_content.clear();
        } else {
            current_content.push(line);
        }
    }
    
    // Save last section
    if !current_section.is_empty() {
        let normalized_name = normalize_section_name(&current_section);
        sections.insert(normalized_name, current_content.join("\n").trim().to_string());
    }

    sections
}

/// Normalizes section names to standardized keys (e.g., "To-Do" -> "ACTION_ITEMS")
fn normalize_section_name(name: &str) -> String {
    // Clean name: lower case, remove stars/hashes, trim
    let clean_name = name.to_lowercase()
        .replace('*', "")
        .replace('#', "")
        .replace(':', "")
        .trim().to_string();

    if clean_name.contains("meeting info") || clean_name.contains("meeting details") || clean_name.contains("header") {
        "INFO".to_string()
    } else if clean_name.contains("attendees") || clean_name.contains("participant") || clean_name.contains("present") {
        "ATTENDEES".to_string()
    } else if clean_name.contains("highlights") || clean_name.contains("discussion") || clean_name.contains("key points") || clean_name.contains("record") {
        "HIGHLIGHTS".to_string()
    } else if clean_name.contains("action item") || clean_name.contains("tasks") || clean_name.contains("to-do") || clean_name.contains("plan") {
        "ACTION_ITEMS".to_string()
    } else if clean_name.contains("next meeting") || clean_name.contains("follow-up") || clean_name.contains("schedule") {
        "NEXT_MEETING".to_string()
    } else if clean_name.contains("absent") || clean_name.contains("absentee") || clean_name.contains("not present") {
        "ABSENT".to_string()
    } else {
        clean_name // Return as is for everything else
    }
}

/// Fills the Action Items table row by row (9-column format)
fn fill_action_items_table(sheet: &mut Worksheet, table_markdown: &str, start_row: u32) {
    let mut current_row = start_row;
    
    // Very basic markdown table parser
    for line in table_markdown.lines() {
        let parts: Vec<&str> = line.split('|').map(|s| s.trim()).filter(|s| !s.is_empty()).collect();
        
        // Skip header and separator lines
        if parts.is_empty() || parts[0].contains("---") || parts[0].to_lowercase().contains("sr.no") || parts[0].to_lowercase().contains("s.no") {
            continue;
        }

        // Fill columns: B (Sr.No), C (Type), D (Forum), E (Desc), F (Resp), G (Date), H (Status), I (SIL), J (Remark)
        for (col_idx, part) in parts.iter().enumerate() {
            let col_name = match col_idx {
                0 => "B",
                1 => "C",
                2 => "D",
                3 => "E",
                4 => "F",
                5 => "G",
                6 => "H",
                7 => "I",
                8 => "J",
                _ => "",
            };
            
            if !col_name.is_empty() {
                sheet.get_cell_mut(format!("{}{}", col_name, current_row)).set_value(part.to_string());
            }
        }
        current_row += 1;
    }
}

/// Helper to verify that the required Excel template is present in the resources
pub fn check_template_exists(app: &AppHandle) -> bool {
    let template_rel_path = std::path::Path::new("templates").join("MoM Format_T&D Plant.xlsx");
    if let Some(template_path) = crate::utils::resolve_resource_path(app, template_rel_path.to_str().unwrap()) {
        let exists = template_path.exists();
            if exists {
                info!("✅ Professional Excel template found: {:?}", template_path);
            } else {
                error!("❌ Professional Excel template MISSING: {:?}", template_path);
            }
            exists
        }
        Err(e) => {
            error!("❌ Failed to resolve resource directory: {}", e);
            false
        }
    }
}

/// Scans the system's temporary directory for orphaned Excel exports and purges old ones
pub fn cleanup_temporary_exports() {
    let temp_dir = std::env::temp_dir();
    let prefix = "MoM_TD_Plant_";
    let max_age = Duration::from_secs(3600); // 1 hour threshold for orphaned files

    info!("🧹 Background cleanup: Scanning for orphaned Excel exports in {:?}", temp_dir);

    if let Ok(entries) = std::fs::read_dir(&temp_dir) {
        let mut count = 0;
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_file() {
                if let Some(filename) = path.file_name().and_then(|f| f.to_str()) {
                    if filename.starts_with(prefix) && filename.ends_with(".xlsx") {
                        // Check file age
                        if let Ok(metadata) = path.metadata() {
                            if let Ok(modified) = metadata.modified() {
                                if let Ok(elapsed) = SystemTime::now().duration_since(modified) {
                                    if elapsed > max_age {
                                        warn!("Purging orphaned export file: {:?}", path);
                                        if std::fs::remove_file(&path).is_ok() {
                                            count += 1;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
        if count > 0 {
            info!("✅ Successfully purged {} orphaned Excel export(s).", count);
        } else {
            info!("✨ No orphaned Excel exports found.");
        }
    } else {
        error!("❌ Background cleanup failed: Could not read temp directory {:?}", temp_dir);
    }
}
