#!/usr/bin/env python3
"""
Generate PowerPoint presentation from X-ray content
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

def create_title_slide(prs, title, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if subtitle:
        slide.placeholders[1].text = subtitle
    return slide

def create_content_slide(prs, title, content_list):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    
    text_frame = slide.placeholders[1].text_frame
    text_frame.clear()
    
    for item in content_list:
        p = text_frame.add_paragraph()
        p.text = item
        p.level = 0
        p.space_before = Pt(6)
        p.font.size = Pt(18)
    
    return slide

def create_section_slide(prs, title):
    slide = prs.slides.add_slide(prs.slide_layouts[2])
    slide.shapes.title.text = title
    return slide

def main():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Title slide
    create_title_slide(prs, "X-Rays: Creation, Use, and Abuse", 
                      "A Comprehensive Overview")
    
    # What X-Rays Are
    create_section_slide(prs, "What X-Rays Are")
    create_content_slide(prs, "What X-Rays Are", [
        "Electromagnetic radiation",
        "Short wavelengths. High energy.",
        "Wilhelm Röntgen discovered them in 1895",
        "Called X-rays because they were unknown",
        "Wavelength: 0.01 to 10 nanometers"
    ])
    
    # Electromagnetic Spectrum
    create_content_slide(prs, "The Electromagnetic Spectrum", [
        "All electromagnetic radiation travels at light speed",
        "Radio waves: meters to kilometers",
        "Visible light: 400-700 nanometers",
        "X-rays: 0.01-10 nanometers",
        "E = hc/λ",
        "Small wavelength = large energy"
    ])
    
    # Interactions
    create_section_slide(prs, "How X-Rays Interact with Matter")
    
    create_content_slide(prs, "Three Main Interactions", [
        "1. Photoelectric Absorption",
        "2. Compton Scattering",
        "3. Pair Production",
        "",
        "Each depends on energy and target"
    ])
    
    create_content_slide(prs, "Photoelectric Absorption", [
        "X-ray hits electron",
        "Electron absorbs all energy",
        "Electron flies out. X-ray disappears.",
        "Low-energy X-rays. Heavy atoms.",
        "Why lead shields work",
        "Why bones show white on X-rays"
    ])
    
    create_content_slide(prs, "Compton Scattering", [
        "X-ray hits outer electron",
        "Both scatter. Both lose energy.",
        "Medium-energy X-rays. Light atoms.",
        "Creates noise in images",
        "Most of body scatters this way"
    ])
    
    create_content_slide(prs, "Pair Production", [
        "X-ray near nucleus converts to matter",
        "Electron + Positron appear",
        "Only above 1.022 MeV",
        "Einstein's equation in action",
        "Medical X-rays not this strong"
    ])
    
    create_content_slide(prs, "Cross Sections & Attenuation", [
        "Measures interaction probability",
        "Measured in barns: 10⁻²⁴ cm²",
        "I = I₀e⁻ᵘˣ (exponential decay)",
        "Different tissues = different attenuation",
        "This creates the image"
    ])
    
    # Creating X-Rays
    create_section_slide(prs, "Creating X-Rays")
    
    create_content_slide(prs, "The Basic Method", [
        "1. Heat cathode → electrons boil off",
        "2. High voltage accelerates them",
        "3. Hit anode (tungsten)",
        "4. Sudden deceleration",
        "5. Energy converts to X-rays",
        "Bremsstrahlung: 'braking radiation'"
    ])
    
    create_content_slide(prs, "Exotic X-Ray Creation", [
        "Scotch tape in vacuum (triboluminescence)",
        "Particle accelerators (synchrotrons)",
        "Lightning and electrical sparks",
        "Sonoluminescence (collapsing bubbles)",
        "Cosmic sources (black holes, neutron stars)"
    ])
    
    # Focusing X-Rays
    create_section_slide(prs, "Focusing X-Rays")
    
    create_content_slide(prs, "The Challenge", [
        "Glass lenses don't work",
        "X-rays pass straight through",
        "Refractive index ≈ 1",
        "High energy electrons can't respond",
        "Need special techniques"
    ])
    
    create_content_slide(prs, "Focusing Methods", [
        "Grazing incidence mirrors (<1° angles)",
        "Fresnel zone plates (diffraction)",
        "Multilayer mirrors (constructive reflection)",
        "Capillary optics (many tiny reflections)",
        "Compound refractive lenses (many weak lenses)",
        "Crystal optics (Bragg's law)"
    ])
    
    # Medical Uses
    create_section_slide(prs, "Medical Uses")
    
    create_content_slide(prs, "Diagnostic Imaging", [
        "See through flesh, stop at bone",
        "Broken bones, dental, lung diseases",
        "Dense tissue = white. Air = black.",
        "Radiologists read gray shades",
        "Seconds of exposure"
    ])
    
    create_content_slide(prs, "Advanced Medical Imaging", [
        "CT Scans: 3D reconstruction",
        "Fluoroscopy: real-time imaging",
        "Radiation Therapy: kill cancer cells",
        "Each has specific uses and risks"
    ])
    
    # Technology Uses
    create_content_slide(prs, "Technology Uses", [
        "Security screening (airports)",
        "Industrial inspection (welds, castings)",
        "Art & archaeology (hidden layers, mummies)",
        "Crystallography (DNA structure - Photo 51)",
        "Materials science"
    ])
    
    # Military Uses
    create_content_slide(prs, "Military Uses", [
        "Weapons inspection & disarmament",
        "Field medicine (portable X-rays)",
        "Materials testing (aircraft, tanks, ships)",
        "Nuclear weapons development",
        "Prevent combat failures"
    ])
    
    # Criminal Uses
    create_content_slide(prs, "Criminal & Unethical Uses", [
        "Card cheating (see through decks)",
        "Smuggling (detection & evasion)",
        "Industrial espionage (scan devices)",
        "Privacy violations (backscatter imaging)",
        "All regulated, many illegal"
    ])
    
    # Dangers
    create_section_slide(prs, "The Dangers")
    
    create_content_slide(prs, "Ionizing Radiation", [
        "Strip electrons from atoms",
        "Damage cells and DNA",
        "Cause cancer",
        "Cumulative damage",
        "No absolutely safe dose"
    ])
    
    create_content_slide(prs, "Medical Overexposure", [
        "Too many X-rays ordered",
        "CT scan = 100-200 chest X-rays",
        "Children more vulnerable",
        "Cells divide faster = more damage",
        "Ask: Is this necessary?",
        "Ask: What are the alternatives?"
    ])
    
    create_content_slide(prs, "Occupational & Environmental Hazards", [
        "Technicians, dentists, security workers at risk",
        "Must wear lead aprons and dosimeters",
        "Improper disposal poisons environment",
        "Lead, beryllium, radioactive components",
        "Developing countries receive old equipment"
    ])
    
    create_content_slide(prs, "Historical Abuses", [
        "Early workers didn't know dangers",
        "Shoe store X-ray machines (1960s)",
        "Military testing on soldiers",
        "Many died of burns and cancer",
        "Lessons written in blood"
    ])
    
    # Safety
    create_section_slide(prs, "Safety Measures")
    
    create_content_slide(prs, "ALARA Principle", [
        "As Low As Reasonably Achievable",
        "Proper shielding (lead)",
        "Correct exposure settings",
        "Trained operators",
        "Strict protocols"
    ])
    
    create_content_slide(prs, "Protection Methods", [
        "Lead shielding (aprons, walls)",
        "Distance (inverse square law)",
        "Time (minimize exposure)",
        "Regular equipment maintenance",
        "Dosimeters to track exposure"
    ])
    
    create_content_slide(prs, "Regulation", [
        "Licensed facilities",
        "Dose limits set by authorities",
        "Equipment inspection",
        "Enforcement varies by country",
        "FDA, NRC, IAEA standards",
        "Private clinics sometimes cheat"
    ])
    
    # Modern Developments
    create_section_slide(prs, "Modern Developments")
    
    create_content_slide(prs, "Digital Radiography", [
        "Less radiation needed",
        "Better images",
        "Instant results",
        "Electronic sharing",
        "Replace film"
    ])
    
    create_content_slide(prs, "Dose Reduction Technology", [
        "Filtered beams (remove weak X-rays)",
        "Pulsed fluoroscopy",
        "Remove harmful low-energy rays",
        "Patient receives less exposure",
        "Maintain image quality"
    ])
    
    create_content_slide(prs, "Alternative Technologies", [
        "Ultrasound: sound waves, safe for pregnancy",
        "MRI: magnetic fields, expensive but detailed",
        "Choose the right tool for the job",
        "Minimize harm while getting information"
    ])
    
    # Conclusion
    create_section_slide(prs, "Conclusion")
    
    create_content_slide(prs, "Powerful and Useful", [
        "Save lives",
        "Find disease",
        "Cure cancer",
        "Make transportation safer",
        "Advance science"
    ])
    
    create_content_slide(prs, "Dangerous and Deadly", [
        "Kill cells",
        "Cause cancer",
        "Harm workers",
        "Pollute environments",
        "Abused in the past, still abused today"
    ])
    
    create_content_slide(prs, "Use Wisely", [
        "Ask questions",
        "Demand safety",
        "Respect the radiation",
        "Knowledge is protection",
        "",
        "The choice is simple.",
        "The stakes are high."
    ])
    
    # References
    create_content_slide(prs, "Key References", [
        "Bushberg et al. Essential Physics of Medical Imaging",
        "Brenner & Hall. CT radiation exposure",
        "Franklin & Gosling. DNA Photo 51",
        "Camara et al. Scotch tape X-rays",
        "IAEA, NRC, FDA safety standards",
        "",
        "Full bibliography: 20 verified sources"
    ])
    
    # Save
    prs.save('xrays-presentation.pptx')
    print("Created: xrays-presentation.pptx")

if __name__ == "__main__":
    main()
