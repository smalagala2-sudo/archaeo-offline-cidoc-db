#!/usr/bin/env python3
"""
Annual Report PDF Generator - Generates detailed PDF reports by year
"""
import sqlite3
from datetime import datetime
from collections import defaultdict
import os
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, KeepTogether
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch

class AnnualReportPDFGenerator:
    """Generate comprehensive annual PDF reports"""
    
    def __init__(self, db_path='data/archaeology.db'):
        self.db_path = db_path
    
    def get_connection(self):
        """Get database connection"""
        return sqlite3.connect(self.db_path)
    
    def get_years(self):
        """Get all years with artifacts"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT DISTINCT year FROM artifacts WHERE year IS NOT NULL ORDER BY year DESC')
        years = [row[0] for row in cursor.fetchall()]
        conn.close()
        return years
    
    def generate_year_report(self, year, artifact_type=None):
        """Generate data for a specific year, optionally filtered by artifact type"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        report = {
            'year': year,
            'artifact_type': artifact_type,
            'total_artifacts': 0,
            'by_material': defaultdict(int),
            'by_type': defaultdict(int),
            'by_condition': defaultdict(int),
            'by_project': defaultdict(int),
            'by_site': defaultdict(int),
            'total_weight': 0.0,
            'artifact_list': []
        }
        
        # Build WHERE clause with optional type filter
        where_clause = 'WHERE year = ?'
        params = [year]
        
        if artifact_type:
            where_clause += ' AND coin_type = ?'
            params.append(artifact_type)
        
        # Get total artifacts
        cursor.execute(f'SELECT COUNT(*) FROM artifacts {where_clause}', params)
        report['total_artifacts'] = cursor.fetchone()[0]
        
        # Get by material
        cursor.execute(f'''
            SELECT material, COUNT(*) FROM artifacts 
            {where_clause} AND material IS NOT NULL
            GROUP BY material
            ORDER BY COUNT(*) DESC
        ''', params)
        for material, count in cursor.fetchall():
            if material.strip():
                report['by_material'][material] = count
        
        # Get by type
        cursor.execute(f'''
            SELECT coin_type, COUNT(*) FROM artifacts 
            {where_clause} AND coin_type IS NOT NULL
            GROUP BY coin_type
            ORDER BY COUNT(*) DESC
        ''', params)
        for atype, count in cursor.fetchall():
            if atype and atype.strip():
                report['by_type'][atype] = count
        
        # Get by condition
        cursor.execute(f'''
            SELECT condition, COUNT(*) FROM artifacts 
            {where_clause} AND condition IS NOT NULL
            GROUP BY condition
            ORDER BY COUNT(*) DESC
        ''', params)
        for condition, count in cursor.fetchall():
            if condition.strip():
                report['by_condition'][condition] = count
        
        # Get by project
        cursor.execute(f'''
            SELECT project, COUNT(*) FROM artifacts 
            {where_clause} AND project IS NOT NULL
            GROUP BY project
            ORDER BY COUNT(*) DESC
        ''', params)
        for project, count in cursor.fetchall():
            if project.strip():
                report['by_project'][project] = count
        
        # Get by site
        cursor.execute(f'''
            SELECT excavation_site, COUNT(*) FROM artifacts 
            {where_clause} AND excavation_site IS NOT NULL
            GROUP BY excavation_site
            ORDER BY COUNT(*) DESC
        ''', params)
        for site, count in cursor.fetchall():
            if site.strip():
                report['by_site'][site] = count
        
        # Get total weight
        cursor.execute(f'''
            SELECT SUM(CAST(SUBSTR(weight, 1, INSTR(weight||'x', ' ')) AS REAL))
            FROM artifacts 
            {where_clause} AND weight IS NOT NULL AND weight != ""
        ''', params)
        weight = cursor.fetchone()[0]
        report['total_weight'] = weight if weight else 0.0
        
        # Get all artifacts for detailed listing
        cursor.execute(f'''
            SELECT reg_number, name_en, material, coin_type, quantity, condition, excavation_site
            FROM artifacts
            {where_clause}
            ORDER BY id DESC
        ''', params)
        report['artifact_list'] = cursor.fetchall()
        
        conn.close()
        return report
    
    def create_pdf_report(self, year, artifact_type=None, output_dir='reports'):
        """Create and save PDF report for a year, optionally filtered by artifact type"""
        os.makedirs(output_dir, exist_ok=True)
        
        report = self.generate_year_report(year, artifact_type)
        
        # Build filename
        if artifact_type:
            filename = os.path.join(output_dir, f"Annual_Report_{year}_{artifact_type.replace(' ', '_')}.pdf")
        else:
            filename = os.path.join(output_dir, f"Annual_Report_{year}.pdf")
        
        # Create title with type filter info
        title_text = f"Archaeological Artifacts Annual Report - {year}"
        if artifact_type:
            title_text += f" ({artifact_type})"
        
        # Create PDF
        doc = SimpleDocTemplate(filename, pagesize=landscape(A4), topMargin=0.5*inch, bottomMargin=0.5*inch)
        story = []
        styles = getSampleStyleSheet()
        
        # Title styles
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=24,
            textColor=colors.HexColor('#1a1a1a'),
            spaceAfter=12,
            alignment=1
        )
        
        heading_style = ParagraphStyle(
            'CustomHeading',
            parent=styles['Heading2'],
            fontSize=14,
            textColor=colors.HexColor('#2c3e50'),
            spaceAfter=10,
            spaceBefore=10,
            borderColor=colors.HexColor('#3498db'),
            borderPadding=5
        )
        
        # Title
        story.append(Paragraph(title_text, title_style))
        story.append(Spacer(1, 0.2*inch))
        
        # Summary section
        story.append(Paragraph("📊 SUMMARY", heading_style))
        summary_data = [
            ["Total Artifacts", str(report['total_artifacts'])],
            ["Total Weight (kg)", f"{report['total_weight']:.2f}"],
        ]
        summary_table = Table(summary_data, colWidths=[3*inch, 2*inch])
        summary_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#ecf0f1')),
            ('TEXTCOLOR', (0, 0), (-1, -1), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
            ('TOPPADDING', (0, 0), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 1, colors.grey),
        ]))
        story.append(summary_table)
        story.append(Spacer(1, 0.2*inch))
        
        # Materials section
        if report['by_material']:
            story.append(Paragraph("📦 ARTIFACTS BY MATERIAL", heading_style))
            material_data = [["Material", "Count", "Percentage"]]
            for material, count in sorted(report['by_material'].items(), key=lambda x: x[1], reverse=True):
                pct = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                material_data.append([material[:40], str(count), f"{pct:.1f}%"])
            
            material_table = Table(material_data, colWidths=[3.5*inch, 1.5*inch, 1.5*inch])
            material_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3498db')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#ecf0f1')]),
            ]))
            story.append(material_table)
            story.append(Spacer(1, 0.15*inch))
        
        # Artifact Types section
        if report['by_type']:
            story.append(Paragraph("🏛️ ARTIFACTS BY TYPE", heading_style))
            type_data = [["Type", "Count", "Percentage"]]
            for atype, count in sorted(report['by_type'].items(), key=lambda x: x[1], reverse=True)[:15]:
                pct = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                type_data.append([atype[:40], str(count), f"{pct:.1f}%"])
            
            type_table = Table(type_data, colWidths=[3.5*inch, 1.5*inch, 1.5*inch])
            type_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#27ae60')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#ecf0f1')]),
            ]))
            story.append(type_table)
            story.append(Spacer(1, 0.15*inch))
        
        # Condition section
        if report['by_condition']:
            story.append(Paragraph("🔍 CONDITION STATUS", heading_style))
            condition_data = [["Condition", "Count", "Percentage"]]
            for condition, count in sorted(report['by_condition'].items(), key=lambda x: x[1], reverse=True):
                pct = (count / report['total_artifacts'] * 100) if report['total_artifacts'] > 0 else 0
                condition_data.append([condition, str(count), f"{pct:.1f}%"])
            
            condition_table = Table(condition_data, colWidths=[3.5*inch, 1.5*inch, 1.5*inch])
            condition_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e74c3c')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#ecf0f1')]),
            ]))
            story.append(condition_table)
            story.append(Spacer(1, 0.15*inch))
        
        # Excavation Sites section
        if report['by_site']:
            story.append(Paragraph("📍 EXCAVATION SITES", heading_style))
            site_data = [["Excavation Site", "Count"]]
            for site, count in sorted(report['by_site'].items(), key=lambda x: x[1], reverse=True):
                site_data.append([site[:50], str(count)])
            
            site_table = Table(site_data, colWidths=[5*inch, 1*inch])
            site_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#8e44ad')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (0, -1), 'LEFT'),
                ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#ecf0f1')]),
            ]))
            story.append(site_table)
            story.append(Spacer(1, 0.15*inch))
        
        # Add page break before detailed artifact list
        story.append(PageBreak())
        
        # Detailed Artifact List - with pagination (100 per page)
        story.append(Paragraph(f"📋 DETAILED ARTIFACT LIST - ALL {len(report['artifact_list'])} ARTIFACTS", heading_style))
        story.append(Spacer(1, 0.1*inch))
        
        if report['artifact_list']:
            artifacts_per_page = 100
            total_artifacts = len(report['artifact_list'])
            
            for page_num, start_idx in enumerate(range(0, total_artifacts, artifacts_per_page), 1):
                end_idx = min(start_idx + artifacts_per_page, total_artifacts)
                page_artifacts = report['artifact_list'][start_idx:end_idx]
                
                # Add page number if not first page
                if start_idx > 0:
                    story.append(PageBreak())
                    story.append(Paragraph(f"📋 DETAILED ARTIFACT LIST - PAGE {page_num} (artifacts {start_idx+1} to {end_idx})", heading_style))
                    story.append(Spacer(1, 0.1*inch))
                
                # Create table for this page
                artifact_data = [["Reg #", "Name", "Material", "Type", "Qty", "Condition", "Site"]]
                
                for reg_num, name, material, atype, qty, condition, site in page_artifacts:
                    name_short = (name[:20] + "...") if name and len(name) > 20 else name or ""
                    material_short = (material[:12] + "...") if material and len(material) > 12 else material or ""
                    type_short = (atype[:12] + "...") if atype and len(atype) > 12 else atype or ""
                    site_short = (site[:15] + "...") if site and len(site) > 15 else site or ""
                    
                    artifact_data.append([
                        reg_num or "",
                        name_short,
                        material_short,
                        type_short,
                        str(qty) if qty else "-",
                        condition or "-",
                        site_short
                    ])
                
                artifact_table = Table(artifact_data, colWidths=[0.8*inch, 1.2*inch, 1*inch, 1*inch, 0.5*inch, 0.9*inch, 1.6*inch])
                artifact_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#34495e')),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                    ('ALIGN', (4, 0), (4, -1), 'CENTER'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, -1), 7),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#ecf0f1')]),
                ]))
                story.append(artifact_table)
                story.append(Spacer(1, 0.1*inch))
        
        # Add footer
        story.append(Spacer(1, 0.3*inch))
        footer_style = ParagraphStyle(
            'Footer',
            parent=styles['Normal'],
            fontSize=8,
            textColor=colors.grey,
            alignment=2
        )
        footer_text = f"Report Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Total Pages: Multiple | Total Artifacts: {len(report['artifact_list'])}"
        story.append(Paragraph(footer_text, footer_style))
        
        # Build PDF
        doc.build(story)
        return filename


if __name__ == "__main__":
    gen = AnnualReportPDFGenerator()
    
    print("📊 Annual Report PDF Generator")
    print("=" * 70)
    
    years = gen.get_years()
    print(f"Available Years: {', '.join(map(str, years))}\n")
    
    for year in years:
        print(f"Generating PDF report for {year}...")
        filename = gen.create_pdf_report(year)
        print(f"✅ Report saved: {filename}\n")
    
    print("=" * 70)
    print("✅ All annual reports generated successfully!")
