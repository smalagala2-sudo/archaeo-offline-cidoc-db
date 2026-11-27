#!/usr/bin/env python3
"""
Spell Checker Module for Artifact Data
Uses fuzzy matching to suggest corrections for misspelled words
"""
from difflib import SequenceMatcher
import sqlite3

class ArtifactSpellChecker:
    """Check and suggest corrections for artifact-related terms"""
    
    def __init__(self, db_path='data/archaeology.db'):
        self.db_path = db_path
        self.suggestions_cache = {}
        self.load_valid_terms()
    
    def load_valid_terms(self):
        """Load valid terms from database"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        self.materials = []
        self.artifact_types = []
        self.conditions = []
        self.storages = []
        self.projects = []
        self.sites = []
        
        # Load materials
        cursor.execute('SELECT DISTINCT material FROM artifacts WHERE material IS NOT NULL AND material != ""')
        self.materials = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        # Load artifact types
        cursor.execute('SELECT DISTINCT coin_type FROM artifacts WHERE coin_type IS NOT NULL AND coin_type != ""')
        self.artifact_types = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        # Load conditions
        cursor.execute('SELECT DISTINCT condition FROM artifacts WHERE condition IS NOT NULL AND condition != ""')
        self.conditions = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        # Load storages
        cursor.execute('SELECT DISTINCT storage FROM artifacts WHERE storage IS NOT NULL AND storage != ""')
        self.storages = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        # Load projects
        cursor.execute('SELECT DISTINCT project FROM artifacts WHERE project IS NOT NULL AND project != ""')
        self.projects = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        # Load sites
        cursor.execute('SELECT DISTINCT excavation_site FROM artifacts WHERE excavation_site IS NOT NULL AND excavation_site != ""')
        self.sites = [row[0].strip() for row in cursor.fetchall() if row[0]]
        
        conn.close()
    
    def similarity(self, s1, s2):
        """Calculate similarity between two strings (0-1)"""
        return SequenceMatcher(None, s1.lower(), s2.lower()).ratio()
    
    def get_suggestions(self, word, field_type='material', threshold=0.6, max_suggestions=5):
        """
        Get spelling suggestions for a word
        
        Args:
            word: The word to check
            field_type: 'material', 'type', 'condition', 'storage', 'project', 'site'
            threshold: Minimum similarity score (0-1)
            max_suggestions: Maximum suggestions to return
        
        Returns:
            List of (suggestion, similarity_score) tuples
        """
        if not word or len(word.strip()) == 0:
            return []
        
        word = word.strip()
        
        # Select dictionary based on field type
        if field_type == 'material':
            dictionary = self.materials
        elif field_type == 'type':
            dictionary = self.artifact_types
        elif field_type == 'condition':
            dictionary = self.conditions
        elif field_type == 'storage':
            dictionary = self.storages
        elif field_type == 'project':
            dictionary = self.projects
        elif field_type == 'site':
            dictionary = self.sites
        else:
            # Combine all dictionaries
            dictionary = self.materials + self.artifact_types + self.conditions + self.storages + self.projects + self.sites
        
        # Calculate similarities
        scores = []
        for term in dictionary:
            sim = self.similarity(word, term)
            if sim >= threshold:
                scores.append((term, sim))
        
        # Sort by similarity (descending) and return top suggestions
        scores.sort(key=lambda x: x[1], reverse=True)
        return scores[:max_suggestions]
    
    def check_field(self, value, field_type='material'):
        """
        Check if a field value exists in the database
        
        Args:
            value: The value to check
            field_type: Type of field
        
        Returns:
            (is_valid, suggestions) tuple
        """
        if not value or len(value.strip()) == 0:
            return (True, [])  # Empty is valid
        
        value = value.strip()
        
        # Select dictionary
        if field_type == 'material':
            dictionary = self.materials
        elif field_type == 'type':
            dictionary = self.artifact_types
        elif field_type == 'condition':
            dictionary = self.conditions
        elif field_type == 'storage':
            dictionary = self.storages
        elif field_type == 'project':
            dictionary = self.projects
        elif field_type == 'site':
            dictionary = self.sites
        else:
            dictionary = []
        
        # Check if value exists (case-insensitive)
        is_valid = any(value.lower() == term.lower() for term in dictionary)
        
        if is_valid:
            return (True, [])
        
        # Get suggestions
        suggestions = self.get_suggestions(value, field_type, threshold=0.5, max_suggestions=3)
        return (False, suggestions)


if __name__ == "__main__":
    checker = ArtifactSpellChecker()
    
    # Test examples
    print("🔤 Artifact Spell Checker Demo")
    print("=" * 70)
    
    test_cases = [
        ("Metel", "material"),
        ("Cermaic", "type"),
        ("Dammaged", "condition"),
        ("Iron", "material"),
        ("Terracota", "type"),
    ]
    
    for word, field_type in test_cases:
        is_valid, suggestions = checker.check_field(word, field_type)
        status = "✅ VALID" if is_valid else "❌ INVALID"
        print(f"\n{status} | {field_type.upper()}: '{word}'")
        
        if suggestions:
            print(f"   💡 Suggestions:")
            for suggestion, score in suggestions:
                print(f"      • {suggestion} ({score*100:.0f}% match)")
