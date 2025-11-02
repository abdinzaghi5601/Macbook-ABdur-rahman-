#!/usr/bin/env python3
"""
Script to embed CSV data into the HTML file so it can run without a web server
"""

import csv
import json

# Read the CSV file
csv_data = []
with open('Price list for HTML.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    for row in reader:
        csv_data.append({
            'code': row['Item Code'],
            'name': row['Item Name'],
            'baseRate': float(row['Base Rate']) if row['Base Rate'] else 0,
            'resident': float(row['Resident']) if row['Resident'] else 0,
            'visitor': float(row['Visitor']) if row['Visitor'] else 0
        })

# Read the original HTML file
with open('pos_calculator.html', 'r', encoding='utf-8') as f:
    html_content = f.read()

# Create the embedded data JavaScript
embedded_data = f"const EMBEDDED_PRICE_DATA = {json.dumps(csv_data, ensure_ascii=False)};\n"

# Find where to insert the embedded data (right after <script>)
script_tag = '<script>'
script_pos = html_content.find(script_tag)

if script_pos != -1:
    # Insert the embedded data right after <script>
    insert_pos = script_pos + len(script_tag)
    new_html = (html_content[:insert_pos] +
                '\n        // Embedded price data\n        ' +
                embedded_data +
                html_content[insert_pos:])

    # Now modify the loadPriceList function to use embedded data
    # Find and replace the fetch-based loadPriceList function
    old_load_function_start = new_html.find('async function loadPriceList() {')
    old_load_function_end = new_html.find('loadPriceList();')

    if old_load_function_start != -1 and old_load_function_end != -1:
        # Find the closing brace of the function
        brace_count = 0
        pos = old_load_function_start
        func_end = -1
        found_first_brace = False

        for i in range(old_load_function_start, old_load_function_end):
            if new_html[i] == '{':
                brace_count += 1
                found_first_brace = True
            elif new_html[i] == '}':
                brace_count -= 1
                if found_first_brace and brace_count == 0:
                    func_end = i + 1
                    break

        if func_end != -1:
            # Replace with new function that uses embedded data
            new_function = '''async function loadPriceList() {
            try {
                priceData = EMBEDDED_PRICE_DATA;
                displayItems(priceData);
            } catch (error) {
                document.getElementById('itemsList').innerHTML = '<div class="no-results">Error loading price list.</div>';
                console.error('Error loading price list:', error);
            }
        }'''

            new_html = new_html[:old_load_function_start] + new_function + new_html[func_end:]

    # Write the new HTML file
    with open('pos_calculator_embedded.html', 'w', encoding='utf-8') as f:
        f.write(new_html)

    print("✓ Successfully created 'pos_calculator_embedded.html'")
    print("✓ This file includes all price data and can be opened directly in a browser")
    print(f"✓ Embedded {len(csv_data)} items from the CSV file")
else:
    print("✗ Error: Could not find <script> tag in HTML file")
