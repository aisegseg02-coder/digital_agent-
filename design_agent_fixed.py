import os
import json
import re
from groq import Groq
import pandas as pd
from openpyxl import load_workbook

# Optional Vertex AI import
try:
    import vertexai
    from vertexai.preview.vision_models import ImageGenerationModel
    HAS_VERTEX = True
except ImportError:
    HAS_VERTEX = False

def get_groq_client(api_key=None):
    """Get Groq client with API key"""
    if api_key:
        return Groq(api_key=api_key)
    
    # Try environment variable
    api_key = os.getenv("GROQ_API_KEY")
    if api_key:
        return Groq(api_key=api_key)
    
    return None


def extract_excel_to_json(excel_path, sheet_name="Content Plan"):
    """
    ROBUST Excel extraction with detailed logging
    """
    try:
        print(f"\n{'='*70}")
        print(f"STAGE 0: EXCEL EXTRACTION")
        print(f"{'='*70}")
        print(f"📁 File: {excel_path}")
        print(f"📄 Target sheet: {sheet_name}")
        
        # Check file exists
        if not os.path.exists(excel_path):
            print(f" File not found!")
            return {"brand": "Kenan", "source": {}, "designs": [], "error": "File not found"}
        
        # Read Excel
        with pd.ExcelFile(excel_path) as xl_file:
            print(f"\n📊 Available sheets: {xl_file.sheet_names}")
            
            # Find target sheet
            target_sheet = None
            if sheet_name in xl_file.sheet_names:
                target_sheet = sheet_name
                print(f"✓ Found sheet: '{target_sheet}'")
            else:
                print(f" Sheet '{sheet_name}' not found, trying alternatives...")
                # Try case-insensitive
                for sheet in xl_file.sheet_names:
                    if sheet.lower() == sheet_name.lower():
                        target_sheet = sheet
                        print(f"✓ Found sheet (case-insensitive): '{target_sheet}'")
                        break
                
                # If still not found, use first sheet
                if not target_sheet:
                    target_sheet = xl_file.sheet_names[0]
                    print(f" Using first sheet: '{target_sheet}'")
            
            # Read raw data within the context to ensure closure
            df_raw = pd.read_excel(xl_file, sheet_name=target_sheet, header=None)
            print(f"\n📊 Raw dimensions: {len(df_raw)} rows × {len(df_raw.columns)} columns")
            
            # Show first few rows
            print(f"\n👀 First 3 rows (raw):")
            for i in range(min(3, len(df_raw))):
                row_preview = [str(x)[:20] for x in df_raw.iloc[i][:5] if pd.notna(x)]
                print(f"   Row {i}: {row_preview}")
            
            # Find header row
            header_row_idx = None
            print(f"\n🔍 Searching for header row...")
            
            for idx in range(min(20, len(df_raw))):
                row = df_raw.iloc[idx]
                row_str = [str(cell).strip().upper() for cell in row if pd.notna(cell)]
                
                # Check for header indicators
                has_num = any('NUM' in s or '#' in s for s in row_str)
                has_design = any('DESIGN' in s or 'TEXT' in s or 'HEADLINE' in s for s in row_str)
                has_copy = any('COPY' in s or 'CAPTION' in s or 'DESCRIPTION' in s for s in row_str)
                
                if has_num or (has_design and has_copy):
                    header_row_idx = idx
                    print(f"✓ Header found at row {idx}: {row_str[:5]}")
                    break
            
            if header_row_idx is None:
                header_row_idx = 0
                print(f" No header found, using row 0")
            
            # Read with header using the already open xl_file
            df = pd.read_excel(xl_file, sheet_name=target_sheet, header=header_row_idx)
        
        # File is now closed. Continue processing df.
        print(f"\n After header: {len(df)} rows × {len(df.columns)} columns")
        
        # Show original columns
        print(f"\n Original columns:")
        for i, col in enumerate(df.columns, 1):
            print(f"   {i}. '{col}'")
        
        # Clean data
        df = df.dropna(how='all')  # Remove completely empty rows
        print(f"\n🧹 After removing empty rows: {len(df)} rows")
        
        if len(df) == 0:
            print(f" No data rows remain after cleaning!")
            return {
                "brand": "Kenan",
                "source": {"file": os.path.basename(excel_path), "sheet": target_sheet},
                "designs": [],
                "error": "No data rows found"
            }
        
        # Normalize column names
        df.columns = [str(col).strip().lower().replace(" ", "_") for col in df.columns]
        
        print(f"\n📋 Normalized columns:")
        for i, col in enumerate(df.columns, 1):
            print(f"   {i}. '{col}'")
        
        # Column mapping
        column_mapping = {
            'num': ['num', 'number', '#', 'no', 'no.', 'n', 'id'],
            'design_text': ['design_text', 'design', 'text', 'headline', 'title'],
            'copy': ['copy', 'caption', 'description', 'body', 'content'],
            'type_of_content': ['type_of_content', 'type', 'content_type', 'category'],
            'design_size': ['design_size', 'size', 'dimensions'],
            'inspiration': ['inspiration', 'reference', 'mood', 'style', 'inspiration_post'],
            'product_name': ['product_name', 'product'],
            'product_link': ['product_link', 'link', 'url'],
            'designs_link': ['designs_link', 'design_link'],
            'hashtags': ['hashtags', 'tags', 'hash'],
            'real_needs': ['real_needs', 'needs', 'real_need', 'requirements']
        }
        
        # Map columns
        actual_columns = {}
        print(f"\n🗺️ Column mapping:")
        
        for target, variations in column_mapping.items():
            found = False
            for var in variations:
                if var in df.columns:
                    actual_columns[target] = var
                    print(f"   ✓ {target:20s} -> '{var}'")
                    found = True
                    break
            
            # Partial match as fallback
            if not found:
                for col in df.columns:
                    if any(var in col for var in variations):
                        actual_columns[target] = col
                        print(f"   ✓ {target:20s} -> '{col}' (partial)")
                        found = True
                        break
            
            if not found:
                print(f"   ✗ {target:20s} -> NOT FOUND")
        
        if len(actual_columns) == 0:
            print(f"\n ERROR: No columns could be mapped!")
            print(f"\n💡 Using fallback: First 3 columns as num, design_text, copy")
            
            # Fallback mapping
            cols = list(df.columns)
            if len(cols) >= 1:
                actual_columns['num'] = cols[0]
            if len(cols) >= 2:
                actual_columns['design_text'] = cols[1]
            if len(cols) >= 3:
                actual_columns['copy'] = cols[2]
            
            print(f"   Fallback mapping: {actual_columns}")
        
        # Extract designs
        print(f"\n📦 Extracting designs...")
        designs = []
        
        for idx, row in df.iterrows():
            design = {}
            has_data = False
            
            # Add mapped fields first
            for field, col_name in actual_columns.items():
                val = row.get(col_name)
                
                if pd.notna(val):
                    val_str = str(val).strip()
                    if val_str and val_str.lower() not in ['nan', 'none', 'nat', '']:
                        design[field] = val_str
                        has_data = True
                    else:
                        design[field] = ""
                else:
                    design[field] = ""
            
            # Add any other non-empty columns as extra details
            for col in df.columns:
                if col not in actual_columns.values():
                    val = row.get(col)
                    if pd.notna(val):
                        val_str = str(val).strip()
                        if val_str and val_str.lower() not in ['nan', 'none', 'nat', '']:
                            # Clean column name for dict key
                            clean_col = str(col).strip().lower().replace(" ", "_")
                            if clean_col not in design:
                                design[clean_col] = val_str
                                has_data = True
            
            # Add if has any data
            if has_data:
                designs.append(design)
                if len(designs) <= 3:  # Show first 3
                    print(f"   ✓ Design {len(designs)}:")
                    print(f"      NUM: {design.get('num', 'N/A')}")
                    print(f"      Design Text: {design.get('design_text', 'N/A')[:40]}...")
                    print(f"      Copy: {design.get('copy', 'N/A')[:40]}...")
        
        print(f"\n{'='*70}")
        print(f"✅ EXTRACTION COMPLETE: {len(designs)} designs")
        print(f"{'='*70}")
        
        if len(designs) == 0:
            print(f"\n NO DESIGNS EXTRACTED!")
            print(f"\nDebug info:")
            print(f"  - DataFrame shape: {df.shape}")
            print(f"  - Columns: {list(df.columns)}")
            print(f"  - First row data:")
            if len(df) > 0:
                for col in df.columns[:5]:
                    print(f"      {col}: {df.iloc[0][col]}")
        
        return {
            "brand": "Kenan",
            "source": {
                "file": os.path.basename(excel_path),
                "sheet": target_sheet
            },
            "designs": designs
        }
        
    except Exception as e:
        print(f"\n EXCEPTION in extract_excel_to_json:")
        print(f"   {str(e)}")
        import traceback
        traceback.print_exc()
        
        return {
            "brand": "Kenan",
            "source": {"file": os.path.basename(excel_path), "sheet": sheet_name},
            "designs": [],
            "error": str(e)
        }


def stage1_analysis(stage0_data, groq_client):
    """Stage 1: Creative Analysis"""
    if not groq_client:
        return {"error": "Groq client not initialized - API key missing"}
    
    if not stage0_data.get('designs'):
        print("\n Stage 1: No designs to analyze")
        return []
    
    print(f"\n{'='*70}")
    print(f"STAGE 1: CREATIVE ANALYSIS")
    print(f"{'='*70}")
    print(f"🎨 Analyzing {len(stage0_data['designs'])} designs...")
    
    SYSTEM = """You are an expert in creative content analysis. Output ONLY valid JSON with this EXACT structure:
{
  "designs_analysis": [
    {
      "design_num": "1",
      "message": "The core message",
      "emotion": "The desired feeling",
      "visual_style": "The visual style",
      "target_audience": "The target audience",
      "key_elements": ["element 1", "element 2"],
      "content_type_analysis": "How the type_of_content (e.g. Story, Post, Reel) affects the design",
      "product_integration": "How to feature the product_name effectively",
      "size_considerations": "How the design_size affects the layout",
      "inspiration_context": "Analysis of inspiration/needs. If an 'inspiration' or 'real_needs' field exists, research and describe similar creative ideas to enhance the result."
    }
  ]
}

CRITICAL: Key must be "designs_analysis" exactly. Output ONLY valid JSON. You MUST analyze ALL input designs. ALL content must be in ARABIC. 
If 'inspiration', 'real_needs', 'product_name', 'type_of_content', or 'design_size' are provided, incorporate them deeply into the analysis to create a cohesive creative strategy."""

    USER = f"""Analyze ALL {len(stage0_data['designs'])} designs and their requirements in ARABIC. Do not skip any designs.
Consider every detail provided, including 'product_name', 'type_of_content', 'design_size', 'inspiration', and 'real_needs'. 
Brainstorm enhanced creative concepts for each design:
{json.dumps(stage0_data['designs'], ensure_ascii=False, indent=2)[:3500]}

Output ONLY valid JSON with key "designs_analysis" in ARABIC."""

    try:
        result = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {"role": "system", "content": SYSTEM},
                {"role": "user", "content": USER}
            ],
            response_format={"type": "json_object"},
            temperature=0.3,
            max_tokens=4000
        )

        raw = result.choices[0].message.content
        print(f"📥 AI Response: {len(raw)} chars")
        
        response_json = json.loads(raw)
        print(f"🔑 Keys in response: {list(response_json.keys())}")
        
        # Extract analysis
        analysis = (response_json.get("designs_analysis") or 
                   response_json.get("designs") or 
                   response_json.get("analysis") or 
                   (response_json if isinstance(response_json, list) else []))
        
        print(f" Stage 1 complete: {len(analysis)} designs analyzed")
        return analysis
        
    except Exception as e:
        print(f" Stage 1 error: {str(e)}")
        import traceback
        traceback.print_exc()
        return {"error": str(e)}


def stage2_pippit_prompts(stage1_output, groq_client):
    """Stage 2: Pippit Prompts"""
    if not groq_client:
        return {"error": "Groq client not initialized - API key missing"}
    
    if not stage1_output or isinstance(stage1_output, dict) and stage1_output.get("error"):
        print("\n Stage 2: No input or error from stage 1")
        return []
    
    print(f"\n{'='*70}")
    print(f"STAGE 2: PIPPIT PROMPTS")
    print(f"{'='*70}")
    print(f"🖼️ Generating prompts for {len(stage1_output)} designs...")
    
    SYSTEM = """You are a prompt engineer. Output ONLY valid JSON with this EXACT structure:
{{
  "prompts": [
    {{
      "design_num": "1",
      "pippit_prompt": "وصف تفصيلي للتصميم باللغة العربية...",
      "layout_notes": ["ملحوظة 1", "ملحوظة 2"]
    }}
  ]
}}

CRITICAL: Key must be "prompts" exactly. Output ONLY valid JSON in ARABIC. You MUST generate prompts for ALL {} input designs. 
Use the 'inspiration_context', 'product_integration', and 'content_type_analysis' provided in the analysis to enhance the creative depth and technical accuracy of the prompts."""

    USER = f"""Generate Pippit prompts for ALL {len(stage1_output)} designs in ARABIC. Do not skip any designs.
Incorporate the creative ideas and technical considerations (product, size, type) from the analysis:
{json.dumps(stage1_output, ensure_ascii=False, indent=2)[:2500]}

Output ONLY valid JSON with key "prompts" in ARABIC."""

    try:
        result = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {"role": "system", "content": SYSTEM.format(len(stage1_output))},
                {"role": "user", "content": USER}
            ],
            response_format={"type": "json_object"},
            temperature=0.2,
            max_tokens=4000
        )

        raw = result.choices[0].message.content
        print(f" AI Response: {len(raw)} chars")
        
        response_json = json.loads(raw)
        print(f"🔑 Keys: {list(response_json.keys())}")
        
        prompts = (response_json.get("prompts") or 
                  response_json.get("designs") or 
                  (response_json if isinstance(response_json, list) else []))
        
        print(f" Stage 2 complete: {len(prompts)} prompts")
        return prompts
        
    except Exception as e:
        print(f" Stage 2 error: {str(e)}")
        import traceback
        traceback.print_exc()
        return {"error": str(e)}


def stage3_final_prompts(stage1_output, stage2_output, groq_client):
    """Stage 3: Final Prompts"""
    if not groq_client:
        return {"error": "Groq client not initialized - API key missing"}
    
    if not stage2_output or isinstance(stage2_output, dict) and stage2_output.get("error"):
        print("\n Stage 3: No input or error from stage 2")
        return []
    
    print(f"\n{'='*70}")
    print(f"STAGE 3: FINAL PROMPTS")
    print(f"{'='*70}")
    print(f"✨ Generating final prompts for {len(stage2_output)} designs...")
    
    SYSTEM = """Generate ImgFX prompts for high-quality image generation. Output ONLY valid JSON with this EXACT structure:
{{
  "final_prompts": [
    {{
      "design_num": "1",
      "imgfx_prompt": "وصف تفصيلي واحترافي للصورة باللغة العربية يشمل الإضاءة، التكوين، الألوان، والتفاصيل البصرية...",
      "negative_prompt": "الأشياء التي يجب تجنبها في الصورة (مثل: نصوص مشوهة، أطراف زائدة، جودة منخفضة)...",
      "aspect_ratio": "4:5",
      "quality_notes": "ملاحظات فنية حول الجودة والأسلوب الفني..."
    }}
  ]
}}

CRITICAL: Key must be "final_prompts" exactly. Output ONLY valid JSON. 
- You MUST generate exactly {} prompts.
- ALL fields MUST be in ARABIC.
- ASPECT RATIO: Use "9:16" for Stories/Reels, "1:1" for Square posts, "4:5" for Portrait posts. Map the 'size_considerations' from analysis to the best ratio.
- QUALITY: Include specific cinematic lighting, high-resolution textures, and professional photography/digital art terminology in Arabic to ensure premium results."""

    USER = f"""Generate final professional image prompts for ALL {len(stage2_output)} designs in ARABIC.
Use the detailed analysis and Pippit prompts to create visually stunning descriptions:
{json.dumps(stage2_output, ensure_ascii=False, indent=2)[:3500]}

Output ONLY valid JSON with key "final_prompts" in ARABIC."""

    try:
        result = groq_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {"role": "system", "content": SYSTEM.format(len(stage2_output))},
                {"role": "user", "content": USER}
            ],
            response_format={"type": "json_object"},
            temperature=0.1,
            max_tokens=4000
        )

        raw = result.choices[0].message.content
        print(f" AI Response: {len(raw)} chars")
        
        response_json = json.loads(raw)
        print(f" Keys: {list(response_json.keys())}")
        
        final = (response_json.get("final_prompts") or 
                response_json.get("prompts") or 
                response_json.get("designs") or 
                (response_json if isinstance(response_json, list) else []))
        
        print(f" Stage 3 complete: {len(final)} prompts")
        return final
        
    except Exception as e:
        print(f" Stage 3 error: {str(e)}")
        import traceback
        traceback.print_exc()
        return {"error": str(e)}


import requests
import urllib.parse
try:
    import google.generativeai as genai
    HAS_GEMINI = True
except ImportError:
    HAS_GEMINI = False

def stage4_generate_images(stage3_output, project_id=None, gemini_api_key=None):
    """Stage 4: Image Generation (Vertex AI, Gemini API, or Pollinations.ai)"""
    print(f"\n{'='*70}")
    print(f"STAGE 4: IMAGE GENERATION")
    if gemini_api_key:
        print("🚀 Mode: GEMINI (Using Google AI Studio - Imagen 3)")
    elif project_id:
        print(f"🚀 Mode: PREMIUM (Using Vertex AI: {project_id})")
    else:
        print("💡 Mode: FREE (Using Pollinations.ai)")
    print(f"{'='*70}")
    
    generated_images = []
    output_dir = "generated_images"
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        
    # Initialize Vertex AI ONLY if project_id is provided
    vertex_model = None
    if project_id and HAS_VERTEX and not gemini_api_key:
        try:
            print(f"⚙️ Initializing Vertex AI...")
            vertexai.init(project=project_id)
            vertex_model = ImageGenerationModel.from_pretrained("imagegeneration@006")
            print("✅ Vertex AI initialized")
        except Exception as e:
            print(f"⚠️ Vertex AI initialization failed: {str(e)}")

    # Initialize Gemini API if key is provided
    gemini_model = None
    if gemini_api_key and HAS_GEMINI:
        try:
            print(f"⚙️ Initializing Gemini API...")
            genai.configure(api_key=gemini_api_key)
            # Use Imagen 3 model
            gemini_model = genai.get_model('models/imagen-3.0-generate-001')
            print("✅ Gemini API initialized (Imagen 3)")
        except Exception as e:
            print(f"⚠️ Gemini API initialization failed: {str(e)}")
            gemini_model = None

    for design in stage3_output:
        num = design.get("design_num", "unknown")
        # Use Arabic prompt for generation
        prompt = design.get("imgfx_prompt")
        aspect_ratio = design.get("aspect_ratio", "1:1")
        
        if not prompt:
            print(f"⚠️ No prompt for Design #{num}, skipping...")
            continue
            
        print(f"🎨 Processing Design #{num} ({aspect_ratio})...")
        img_path = os.path.join(output_dir, f"design_{num}.png")
        
        success = False
        
        # 1. Try Gemini API (Direct Imagen 3) if available
        if gemini_model:
            try:
                print(f"   ✨ Generating via Gemini API (Imagen 3)...")
                # Normalize aspect ratio for Gemini
                # Note: Currently Gemini/Imagen API might have specific requirements
                # We'll use the prompt directly as Gemini Imagen 3 is very capable
                response = gemini_model.generate_images(
                    prompt=prompt,
                    number_of_images=1,
                    aspect_ratio=aspect_ratio if aspect_ratio in ["1:1", "4:5", "3:4", "9:16"] else "1:1"
                )
                if response and response.images:
                    response.images[0].save(img_path)
                    print(f"   ✅ Saved (Gemini API)")
                    success = True
            except Exception as e:
                print(f"   ⚠️ Gemini API failed: {str(e)}")

        # 2. Try Vertex AI (Premium) if available and Gemini not used/failed
        if not success and vertex_model:
            try:
                print(f"    Generating via Vertex AI (Premium)...")
                v_prompt = prompt[:1024]
                
                # Normalize aspect ratio for Vertex (it expects specific strings)
                v_ratio = "1:1"
                if "9:16" in aspect_ratio: v_ratio = "9:16"
                elif "16:9" in aspect_ratio: v_ratio = "16:9"
                elif "4:5" in aspect_ratio: v_ratio = "4:5"
                elif "3:4" in aspect_ratio: v_ratio = "3:4"
                
                v_results = vertex_model.generate_images(
                    prompt=v_prompt,
                    number_of_images=1,
                    aspect_ratio=v_ratio,
                    guidance_scale=15.0
                )
                if v_results and v_results.images:
                    v_results.images[0].save(location=img_path, include_generation_parameters=False)
                    print(f"    Saved (Vertex AI)")
                    success = True
            except Exception as e:
                print(f"    Vertex AI failed: {str(e)}")

        # Fallback/Default to Pollinations.ai (Free)
        if not success:
            try:
                print(f"   Generating via Pollinations.ai (Free)...")
                # Using the Flux model on Pollinations for high quality free generation
                encoded_prompt = urllib.parse.quote(prompt)
                
                # Map aspect ratio to width/height for Pollinations
                width, height = 1024, 1024
                if "9:16" in aspect_ratio: width, height = 576, 1024
                elif "4:5" in aspect_ratio: width, height = 819, 1024
                elif "16:9" in aspect_ratio: width, height = 1024, 576
                
                image_url = f"https://image.pollinations.ai/prompt/{encoded_prompt}?width={width}&height={height}&nologo=true&seed={num}&model=flux"
                
                response = requests.get(image_url, timeout=60)
                if response.status_code == 200:
                    with open(img_path, "wb") as f:
                        f.write(response.content)
                    print(f"    Saved (Pollinations.ai)")
                    success = True
                else:
                    print(f"    API error: Status {response.status_code}")
            except Exception as e:
                print(f"    Error: {str(e)}")
        
        if success:
            generated_images.append({
                "design_num": num,
                "image_path": img_path
            })
    
    return generated_images

def run_full_pipeline(excel_path, sheet_name="Content Plan", api_key=None, generate_images=False, project_id=None, gemini_api_key=None):
    """Run complete pipeline"""
    print("\n" + "="*70)
    print("🚀 DESIGN AGENT PIPELINE")
    print("="*70)
    
    # Initialize Groq client
    groq_client = get_groq_client(api_key)
    if not groq_client:
        error_msg = "GROQ_API_KEY not found. Please set it in Streamlit secrets or environment."
        print(f"❌ {error_msg}")
        return {
            "stage0": {},
            "stage1": [],
            "stage2": [],
            "stage3": [],
            "stage4": [],
            "error": error_msg
        }
    
    print("✓ Groq client initialized")
    
    # Stage 0
    stage0 = extract_excel_to_json(excel_path, sheet_name)
    
    if not stage0.get('designs'):
        print("\n Pipeline stopped: No designs extracted")
        return {
            "stage0": stage0,
            "stage1": [],
            "stage2": [],
            "stage3": [],
            "stage4": [],
            "error": stage0.get("error", "No designs found in Excel")
        }
    
    # Stage 1
    stage1 = stage1_analysis(stage0, groq_client)
    if isinstance(stage1, dict) and stage1.get("error"):
        return {"stage0": stage0, "stage1": [], "stage2": [], "stage3": [], "stage4": [], "error": stage1["error"]}
    if not stage1:
        return {"stage0": stage0, "stage1": [], "stage2": [], "stage3": [], "stage4": [], "error": "Analysis failed"}
    
    # Stage 2
    stage2 = stage2_pippit_prompts(stage1, groq_client)
    if isinstance(stage2, dict) and stage2.get("error"):
        return {"stage0": stage0, "stage1": stage1, "stage2": [], "stage3": [], "stage4": [], "error": stage2["error"]}
    if not stage2:
        return {"stage0": stage0, "stage1": stage1, "stage2": [], "stage3": [], "error": "Pippit failed"}
    
    # Stage 3
    stage3 = stage3_final_prompts(stage1, stage2, groq_client)
    if isinstance(stage3, dict) and stage3.get("error"):
        return {"stage0": stage0, "stage1": stage1, "stage2": stage2, "stage3": [], "stage4": [], "error": stage3["error"]}
    
    # Stage 4: Optional Image Generation
    stage4 = []
    if generate_images:
        stage4 = stage4_generate_images(stage3, project_id=project_id, gemini_api_key=gemini_api_key)
        if isinstance(stage4, dict) and stage4.get("error"):
            print(f" Image generation skipped: {stage4['error']}")
            stage4 = []

    print("\n" + "="*70)
    print(" PIPELINE COMPLETE")
    print("="*70)
    print(f"Designs: {len(stage0['designs'])} → {len(stage1)} → {len(stage2)} → {len(stage3)} → {len(stage4)} images")
    
    return {
        "stage0": stage0,
        "stage1": stage1,
        "stage2": stage2,
        "stage3": stage3,
        "stage4": stage4
    }


def format_final_output(stage3_prompts):
    """Format final prompts in Arabic"""
    if not stage3_prompts:
        return "لا توجد أوامر متاحة"
    
    output = []
    for prompt in stage3_prompts:
        num = prompt.get("design_num", "?")
        block = f"""
{'='*70}
التصميم #{num}
{'='*70}

أمر IMGFX:
{prompt.get('imgfx_prompt', 'N/A')}

الأمر السلبي (NEGATIVE):
{prompt.get('negative_prompt', 'N/A')}

نسبة العرض إلى الارتفاع: {prompt.get('aspect_ratio', '4:5 (1080x1350)')}

ملاحظات الجودة:
{prompt.get('quality_notes', 'N/A')}
"""
        output.append(block)
    
    return "\n".join(output)


if __name__ == "__main__":
    excel_file = "content_plan.xlsx"
    
    if os.path.exists(excel_file):
        # Set generate_images=True to enable image generation
        # Ensure GOOGLE_CLOUD_PROJECT is set in your environment
        results = run_full_pipeline(excel_file, generate_images=False)
        
        if results.get("stage3"):
            print("\n" + format_final_output(results["stage3"]))
            
            if results.get("stage4"):
                print("\n🖼️ GENERATED IMAGES:")
                for img in results["stage4"]:
                    print(f"   - Design #{img['design_num']}: {img['image_path']}")
            
            with open("pipeline_output.json", "w", encoding="utf-8") as f:
                json.dump(results, f, ensure_ascii=False, indent=2)
            
            print("\n Saved to pipeline_output.json")
    else:
        print(f" File not found: {excel_file}")