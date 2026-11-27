#!/usr/bin/env python3
"""
Annual Report Generator for Archaeological Artifacts
Generates detailed reports by year with statistics and analysis
"""
import sqlite3
from datetime import datetime
from collections import defaultdict
import os
import re

class AnnualReportGenerator:
    """Generate annual reports for artifact database"""
    
    def __init__(self, db_path='data/archaeology.db'):
        self.db_path = db_path
    
    def get_connection(self):
        """Get database connection"""
        return sqlite3.connect(self.db_path)
    
    def extract_numeric_weight(self, weight_str):
        """Extract numeric value from weight string (handles units like '06g', '10.5 kg', etc.)"""
        if not weight_str:
            return 0.0
        try:
            # Try direct conversion first
            return float(weight_str)
        except:
            # Extract first numeric value (including decimal)
            match = re.search(r'[\d.]+', str(weight_str))
            if match:
                try:
                    return float(match.group())
                except:
                    return 0.0
            return 0.0
    
    def get_years(self):
        """Get all years with artifacts"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT DISTINCT year FROM artifacts WHERE year IS NOT NULL ORDER BY year DESC')
        years = [row[0] for row in cursor.fetchall()]
        conn.close()
        return years
    
    def generate_year_report(self, year):
        """Generate detailed report for a specific year"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        year_str = str(year)
        
        report = {
            'year': year,
            'total_artifacts': 0,
            'by_material': defaultdict(int),
            'by_type': defaultdict(int),
            'by_condition': defaultdict(int),
            'by_project': defaultdict(int),
            'by_site': defaultdict(int),
            'by_month': defaultdict(int),
            'total_weight': 0.0,
            'artifact_details': []
        }
        
        # Get total artifacts for the year
        cursor.execute('''
            SELECT COUNT(*) FROM artifacts 
            WHERE year = ?
        ''', (year,))
        report['total_artifacts'] = cursor.fetchone()[0]
        
        # Get artifacts by material
        cursor.execute('''
            SELECT material, COUNT(*) FROM artifacts 
            WHERE year = ? AND material IS NOT NULL
            GROUP BY material
            ORDER BY COUNT(*) DESC
        ''', (year,))
        for material, count in cursor.fetchall():
            if material.strip():
                report['by_material'][material] = count
        
        # Get artifacts by type
        cursor.execute('''
            SELECT coin_type, COUNT(*) FROM artifacts 
            WHERE year = ? AND coin_type IS NOT NULL
            GROUP BY coin_type
            ORDER BY COUNT(*) DESC
        ''', (year,))
        for atype, count in cursor.fetchall():
            if atype and atype.strip():
                report['by_type'][atype] = count
        
        # Get artifacts by condition
        cursor.execute('''
            SELECT condition, COUNT(*) FROM artifacts 
            WHERE year = ? AND condition IS NOT NULL
            GROUP BY condition
            ORDER BY COUNT(*) DESC
        ''', (year,))
        for condition, count in cursor.fetchall():
            if condition.strip():
                report['by_condition'][condition] = count
        
        # Get artifacts by project
        cursor.execute('''
            SELECT project, COUNT(*) FROM artifacts 
            WHERE year = ? AND project IS NOT NULL
            GROUP BY project
            ORDER BY COUNT(*) DESC
        ''', (year,))
        for project, count in cursor.fetchall():
            if project.strip():
                report['by_project'][project] = count
        
        # Get artifacts by excavation site
        cursor.execute('''
            SELECT excavation_site, COUNT(*) FROM artifacts 
            WHERE year = ? AND excavation_site IS NOT NULL
            GROUP BY excavation_site
            ORDER BY COUNT(*) DESC
        ''', (year,))
        for site, count in cursor.fetchall():
            if site.strip():
                report['by_site'][site] = count
        
        # Get artifacts by month
        cursor.execute('''
            SELECT SUBSTR(reg_date, 6, 2) as month, COUNT(*) FROM artifacts 
            WHERE year = ? AND reg_date IS NOT NULL
            GROUP BY month
            ORDER BY month
        ''', (year,))
        for month, count in cursor.fetchall():
            if month:
                report['by_month'][month] = count
        
        # Get total weight
        cursor.execute('''
            SELECT SUM(CAST(weight AS REAL)) FROM artifacts 
            WHERE year = ? AND weight IS NOT NULL AND weight != ""
        ''', (year,))
        try:
            weight = cursor.fetchone()[0]
            report['total_weight'] = weight if weight else 0.0
        except:
            # If direct casting fails, calculate from extracted values
            cursor.execute('SELECT weight FROM artifacts WHERE year = ? AND weight IS NOT NULL AND weight != ""', (year,))
            weights = [self.extract_numeric_weight(row[0]) for row in cursor.fetchall()]
            report['total_weight'] = sum(weights) if weights else 0.0
        
        # Get top 10 artifacts for this year
        cursor.execute('''
            SELECT reg_number, name_en, material, quantity, weight, condition
            FROM artifacts
            WHERE year = ?
            ORDER BY id DESC
            LIMIT 10
        ''', (year,))
        report['artifact_details'] = cursor.fetchall()
        
        conn.close()
        return report
    
    def format_report_text(self, year):
        """Format report as text"""
        report = self.generate_year_report(year)
        
        month_names = {
            '01': 'January', '02': 'February', '03': 'March', '04': 'April',
            '05': 'May', '06': 'June', '07': 'July', '08': 'August',
            '09': 'September', '10': 'October', '11': 'November', '12': 'December'
        }
        
        text = []
        text.append("=" * 80)
        text.append(f"ARCHAEOLOGICAL ARTIFACTS ANNUAL REPORT - {year}")
        text.append("=" * 80)
        text.append("")
        
        # Summary
        text.append("📊 SUMMARY")
        text.append("-" * 80)
        text.append(f"Total Artifacts Registered:  {report['total_artifacts']}")
        text.append(f"Total Weight:                 {report['total_weight']:.2f} kg")
        text.append("")
        
        # By Material
        if report['by_material']:
            text.append("📦 ARTIFACTS BY MATERIAL")
            text.append("-" * 80)
            for material, count in sorted(report['by_material'].items(), key=lambda x: x[1], reverse=True):
                percentage = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                text.append(f"  {material:<30} {count:>4} ({percentage:>5.1f}%)")
            text.append("")
        
        # By Type
        if report['by_type']:
            text.append("🏛️  ARTIFACTS BY TYPE")
            text.append("-" * 80)
            for atype, count in sorted(report['by_type'].items(), key=lambda x: x[1], reverse=True):
                percentage = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                text.append(f"  {atype:<30} {count:>4} ({percentage:>5.1f}%)")
            text.append("")
        
        # By Condition
        if report['by_condition']:
            text.append("🔍 ARTIFACTS BY CONDITION")
            text.append("-" * 80)
            for condition, count in sorted(report['by_condition'].items(), key=lambda x: x[1], reverse=True):
                percentage = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                text.append(f"  {condition:<30} {count:>4} ({percentage:>5.1f}%)")
            text.append("")
        
        # By Project
        if report['by_project']:
            text.append("📋 ARTIFACTS BY PROJECT")
            text.append("-" * 80)
            for project, count in sorted(report['by_project'].items(), key=lambda x: x[1], reverse=True):
                text.append(f"  {project:<50} {count:>4}")
            text.append("")
        
        # By Site
        if report['by_site']:
            text.append("📍 ARTIFACTS BY EXCAVATION SITE")
            text.append("-" * 80)
            for site, count in sorted(report['by_site'].items(), key=lambda x: x[1], reverse=True):
                text.append(f"  {site:<50} {count:>4}")
            text.append("")
        
        # By Month
        if report['by_month']:
            text.append("📅 ARTIFACTS BY REGISTRATION MONTH")
            text.append("-" * 80)
            for month in sorted(report['by_month'].keys()):
                count = report['by_month'][month]
                month_name = month_names.get(month, f"Month {month}")
                text.append(f"  {month_name:<30} {count:>4}")
            text.append("")
        
        # Top artifacts
        if report['artifact_details']:
            text.append("⭐ RECENT ARTIFACTS (Last 10)")
            text.append("-" * 80)
            text.append(f"{'Reg Number':<15} {'Name':<25} {'Material':<15} {'Qty':<4} {'Weight':<10} {'Condition':<12}")
            text.append("-" * 80)
            for reg_num, name, material, qty, weight, condition in report['artifact_details']:
                name_short = (name[:22] + "...") if name and len(name) > 25 else name or ""
                material_short = (material[:12] + "...") if material and len(material) > 15 else material or ""
                # Handle weight with units using the extraction method
                weight_val = self.extract_numeric_weight(weight)
                weight_str = f"{weight_val:.1f}" if weight_val > 0 else "-"
                condition_short = condition[:12] if condition else "-"
                text.append(f"{reg_num:<15} {name_short:<25} {material_short:<15} {str(qty):<4} {weight_str:<10} {condition_short:<12}")
            text.append("")
        
        text.append("=" * 80)
        text.append(f"Report Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        text.append("=" * 80)
        
        return "\n".join(text)
    
    def save_report_txt(self, year, output_dir='reports'):
        """Save report as text file"""
        os.makedirs(output_dir, exist_ok=True)
        
        report_text = self.format_report_text(year)
        filename = os.path.join(output_dir, f"Annual_Report_{year}.txt")
        
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(report_text)
        
        return filename
    
    def generate_all_years_report(self):
        """Generate combined report for all years"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        text = []
        text.append("=" * 80)
        text.append("ARCHAEOLOGICAL ARTIFACTS - ALL YEARS SUMMARY")
        text.append("=" * 80)
        text.append("")
        
        # Overall statistics
        cursor.execute('SELECT COUNT(*) FROM artifacts')
        total = cursor.fetchone()[0]
        
        cursor.execute('SELECT COUNT(DISTINCT year) FROM artifacts')
        total_years = cursor.fetchone()[0]
        
        text.append(f"Total Artifacts (All Years):  {total}")
        text.append(f"Years Represented:           {total_years}")
        text.append("")
        
        # By year
        text.append("📅 ARTIFACTS BY YEAR")
        text.append("-" * 80)
        cursor.execute('''
            SELECT year, COUNT(*) FROM artifacts 
            WHERE year IS NOT NULL
            GROUP BY year
            ORDER BY year DESC
        ''')
        for year, count in cursor.fetchall():
            text.append(f"  {year}  :  {count:>4} artifacts")
        
        conn.close()
        
        return "\n".join(text)


if __name__ == "__main__":
    gen = AnnualReportGenerator()
    
    print("📊 Annual Report Generator")
    print("=" * 70)
    
    # Show available years
    years = gen.get_years()
    print(f"\n📅 Available Years: {', '.join(map(str, years))}\n")
    
    # Generate and display report for first year
    if years:
        year = years[0]
        print(f"\n📋 Generating report for {year}...")
        report_text = gen.format_report_text(year)
        print(report_text)
        
        # Save to file
        filename = gen.save_report_txt(year)
        print(f"\n✅ Report saved to: {filename}")
    
    # Generate all years summary
    print("\n" + "=" * 70)
    all_years_report = gen.generate_all_years_report()
    print(all_years_report)
