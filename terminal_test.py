"""
Terminal test script - Run this to see results directly in terminal
"""
import sys
import json
from design_agent_fixed import run_full_pipeline, extract_excel_to_json

def test_stage0_only(excel_path, sheet_name="Content Plan"):
    """Test only Excel extraction"""
    print("\n" + "="*80)
    print("TEST: STAGE 0 ONLY (Excel Extraction)")
    print("="*80)
    
    result = extract_excel_to_json(excel_path, sheet_name)
    
    print("\n" + "="*80)
    print("STAGE 0 RESULT:")
    print("="*80)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    
    # Save to file
    with open("test_stage0_output.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ Saved to: test_stage0_output.json")
    
    if result.get('designs'):
        print(f"\n✅ SUCCESS: Extracted {len(result['designs'])} designs")
        return True
    else:
        print(f"\n❌ FAILED: No designs extracted")
        print(f"\nError: {result.get('error', 'Unknown error')}")
        return False


def test_full_pipeline(excel_path, sheet_name="Content Plan", api_key=None):
    """Test full pipeline"""
    print("\n" + "="*80)
    print("TEST: FULL PIPELINE")
    print("="*80)
    
    if not api_key:
        import os
        api_key = os.getenv("GROQ_API_KEY")
        if not api_key:
            print("\n❌ ERROR: GROQ_API_KEY not found!")
            print("\nPlease set it:")
            print("  export GROQ_API_KEY='your-key-here'  # Linux/Mac")
            print("  set GROQ_API_KEY=your-key-here       # Windows CMD")
            print("  $env:GROQ_API_KEY='your-key-here'    # Windows PowerShell")
            return None
    
    print(f"✅ API Key: {api_key[:10]}...{api_key[-4:]}")
    
    # Run pipeline
    results = run_full_pipeline(excel_path, sheet_name, api_key=api_key)
    
    print("\n" + "="*80)
    print("PIPELINE RESULTS SUMMARY:")
    print("="*80)
    
    print(f"\nStage 0 (Excel): {len(results.get('stage0', {}).get('designs', []))} designs")
    print(f"Stage 1 (Analysis): {len(results.get('stage1', []))} items")
    print(f"Stage 2 (Pippit): {len(results.get('stage2', []))} items")
    print(f"Stage 3 (Final): {len(results.get('stage3', []))} items")
    
    if results.get('error'):
        print(f"\n❌ Error: {results['error']}")
    
    # Save full results
    with open("test_full_output.json", "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ Full results saved to: test_full_output.json")
    
    # Show each stage in detail
    print("\n" + "="*80)
    print("DETAILED RESULTS:")
    print("="*80)
    
    print("\n📊 STAGE 0 - EXCEL EXTRACTION:")
    print("-"*80)
    if results.get('stage0', {}).get('designs'):
        for i, design in enumerate(results['stage0']['designs'][:3], 1):
            print(f"\nDesign {i}:")
            print(json.dumps(design, ensure_ascii=False, indent=2))
        if len(results['stage0']['designs']) > 3:
            print(f"\n... and {len(results['stage0']['designs']) - 3} more")
    else:
        print("❌ No designs extracted")
    
    print("\n🎨 STAGE 1 - ANALYSIS:")
    print("-"*80)
    if results.get('stage1'):
        if isinstance(results['stage1'], list) and len(results['stage1']) > 0:
            print(f"✅ {len(results['stage1'])} analysis items")
            print("\nFirst item:")
            print(json.dumps(results['stage1'][0], ensure_ascii=False, indent=2))
        elif isinstance(results['stage1'], dict):
            print(f"⚠️ Got dict instead of list:")
            print(json.dumps(results['stage1'], ensure_ascii=False, indent=2))
        else:
            print(f"⚠️ Unexpected format: {type(results['stage1'])}")
    else:
        print("❌ No analysis")
    
    print("\n🖼️ STAGE 2 - PIPPIT PROMPTS:")
    print("-"*80)
    if results.get('stage2'):
        if isinstance(results['stage2'], list) and len(results['stage2']) > 0:
            print(f"✅ {len(results['stage2'])} prompts")
            print("\nFirst prompt:")
            print(json.dumps(results['stage2'][0], ensure_ascii=False, indent=2))
        elif isinstance(results['stage2'], dict):
            print(f"⚠️ Got dict instead of list:")
            print(json.dumps(results['stage2'], ensure_ascii=False, indent=2))
        else:
            print(f"⚠️ Unexpected format: {type(results['stage2'])}")
    else:
        print("❌ No prompts")
    
    print("\n✨ STAGE 3 - FINAL PROMPTS:")
    print("-"*80)
    if results.get('stage3'):
        if isinstance(results['stage3'], list) and len(results['stage3']) > 0:
            print(f"✅ {len(results['stage3'])} final prompts")
            print("\nFirst prompt:")
            print(json.dumps(results['stage3'][0], ensure_ascii=False, indent=2))
        elif isinstance(results['stage3'], dict):
            print(f"⚠️ Got dict instead of list:")
            print(json.dumps(results['stage3'], ensure_ascii=False, indent=2))
        else:
            print(f"⚠️ Unexpected format: {type(results['stage3'])}")
    else:
        print("❌ No final prompts")
    
    print("\n" + "="*80)
    
    return results


def main():
    if len(sys.argv) < 2:
        print("Usage:")
        print("  python test_terminal.py <excel_file> [test_type] [api_key]")
        print("\nExamples:")
        print("  python test_terminal.py file.xlsx stage0")
        print("  python test_terminal.py file.xlsx full")
        print("  python test_terminal.py file.xlsx full gsk_abc123...")
        print("\ntest_type options:")
        print("  stage0 - Test only Excel extraction (no API key needed)")
        print("  full   - Test full pipeline (API key required)")
        sys.exit(1)
    
    excel_file = sys.argv[1]
    test_type = sys.argv[2] if len(sys.argv) > 2 else "stage0"
    api_key = sys.argv[3] if len(sys.argv) > 3 else None
    
    # Ask for sheet name
    print(f"\n📁 Excel file: {excel_file}")
    sheet_name = input("Enter sheet name (or press Enter for 'Content Plan'): ").strip()
    if not sheet_name:
        sheet_name = "Content Plan"
    
    print(f"📄 Using sheet: {sheet_name}")
    
    if test_type == "stage0":
        print("\n🧪 Running Stage 0 test (Excel extraction only)...")
        success = test_stage0_only(excel_file, sheet_name)
        
        if success:
            print("\n" + "="*80)
            print("✅ STAGE 0 TEST PASSED")
            print("="*80)
            print("\nNext steps:")
            print("1. Check test_stage0_output.json to see extracted data")
            print("2. If data looks good, run full pipeline test:")
            print(f"   python test_terminal.py '{excel_file}' full YOUR_API_KEY")
        else:
            print("\n" + "="*80)
            print("❌ STAGE 0 TEST FAILED")
            print("="*80)
            print("\nThe problem is in Excel extraction. Check:")
            print("1. Is the file path correct?")
            print("2. Is the sheet name correct?")
            print("3. Does the Excel have data?")
    
    elif test_type == "full":
        print("\n🧪 Running full pipeline test...")
        results = test_full_pipeline(excel_file, sheet_name, api_key)
        
        if results:
            if results.get('stage3') and len(results['stage3']) > 0:
                print("\n" + "="*80)
                print("✅ FULL PIPELINE TEST PASSED")
                print("="*80)
                print("\nAll stages completed successfully!")
                print("Check test_full_output.json for complete results")
            else:
                print("\n" + "="*80)
                print("⚠️ PIPELINE COMPLETED WITH ISSUES")
                print("="*80)
                print("\nSome stages failed. Check the detailed output above.")
                print("Also check test_full_output.json")
    
    else:
        print(f"❌ Unknown test type: {test_type}")
        print("Use 'stage0' or 'full'")


if __name__ == "__main__":
    main()
