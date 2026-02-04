import streamlit as st
import anthropic
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from datetime import datetime
import json
import io
from docx import Document
import PyPDF2
import openpyxl

# Page configuration
st.set_page_config(
    page_title="IT RFP Analyzer - Claude AI",
    page_icon="📊",
    layout="wide"
)

# Initialize session state
if 'analysis_complete' not in st.session_state:
    st.session_state.analysis_complete = False
if 'analysis_results' not in st.session_state:
    st.session_state.analysis_results = None

def extract_text_from_pdf(pdf_file):
    """Extract text from PDF file"""
    pdf_reader = PyPDF2.PdfReader(pdf_file)
    text = ""
    for page in pdf_reader.pages:
        text += page.extract_text()
    return text

def extract_text_from_docx(docx_file):
    """Extract text from Word document"""
    doc = Document(docx_file)
    text = ""
    for paragraph in doc.paragraphs:
        text += paragraph.text + "\n"
    return text

def extract_text_from_excel(excel_file):
    """Extract text from Excel file"""
    wb = openpyxl.load_workbook(excel_file)
    text = ""
    for sheet in wb.worksheets:
        text += f"\n--- Sheet: {sheet.title} ---\n"
        for row in sheet.iter_rows(values_only=True):
            row_text = [str(cell) if cell is not None else "" for cell in row]
            text += "\t".join(row_text) + "\n"
    return text

def analyze_rfp_with_claude(api_key, rfp_content, additional_context=""):
    """Analyze RFP using Claude API"""
    client = anthropic.Anthropic(api_key=api_key)
    
    prompt = f"""You are an expert IT industry consultant specializing in RFP analysis, feasibility assessment, and financial modeling. 

Analyze the following RFP document and provide a comprehensive analysis in JSON format.

RFP CONTENT:
{rfp_content}

{f"ADDITIONAL CONTEXT: {additional_context}" if additional_context else ""}

Provide your analysis in the following JSON structure:

{{
  "executive_summary": "Brief 2-3 sentence overview",
  "rfp_details": {{
    "project_name": "extracted project name",
    "client_name": "client organization",
    "project_scope": "summary of scope",
    "key_requirements": ["requirement 1", "requirement 2", "..."],
    "timelines": "project timeline details",
    "budget_mentioned": "any budget info found or 'Not specified'"
  }},
  "feasibility_analysis": {{
    "technical_feasibility": {{
      "score": 0-100,
      "assessment": "detailed assessment",
      "key_challenges": ["challenge 1", "challenge 2"],
      "required_capabilities": ["capability 1", "capability 2"]
    }},
    "timeline_feasibility": {{
      "score": 0-100,
      "assessment": "can we meet the timeline?",
      "critical_path_items": ["item 1", "item 2"]
    }},
    "resource_feasibility": {{
      "score": 0-100,
      "assessment": "resource availability analysis",
      "team_composition": {{
        "project_managers": 0,
        "architects": 0,
        "senior_developers": 0,
        "developers": 0,
        "qa_engineers": 0,
        "devops_engineers": 0,
        "business_analysts": 0
      }}
    }},
    "overall_feasibility_score": 0-100,
    "recommendation": "GO / NO-GO / GO-WITH-CONDITIONS"
  }},
  "financial_analysis": {{
    "estimated_project_cost": {{
      "labor_costs": 0,
      "infrastructure_costs": 0,
      "software_licenses": 0,
      "third_party_services": 0,
      "contingency_15_percent": 0,
      "total_project_cost": 0
    }},
    "revenue_projection": {{
      "contract_value_estimate": 0,
      "assumptions": "basis for revenue estimate"
    }},
    "profitability": {{
      "gross_margin_percent": 0,
      "net_profit_estimate": 0,
      "break_even_timeline": "months"
    }}
  }},
  "tco_5_year": {{
    "year_1": {{
      "development_costs": 0,
      "operational_costs": 0,
      "maintenance_costs": 0,
      "total": 0
    }},
    "year_2": {{
      "development_costs": 0,
      "operational_costs": 0,
      "maintenance_costs": 0,
      "support_enhancements": 0,
      "total": 0
    }},
    "year_3": {{
      "operational_costs": 0,
      "maintenance_costs": 0,
      "support_enhancements": 0,
      "total": 0
    }},
    "year_4": {{
      "operational_costs": 0,
      "maintenance_costs": 0,
      "support_enhancements": 0,
      "total": 0
    }},
    "year_5": {{
      "operational_costs": 0,
      "maintenance_costs": 0,
      "support_enhancements": 0,
      "total": 0
    }},
    "total_5_year_tco": 0
  }},
  "roi_5_year": {{
    "year_1": {{
      "revenue": 0,
      "costs": 0,
      "net_profit": 0,
      "cumulative_profit": 0,
      "roi_percent": 0
    }},
    "year_2": {{
      "revenue": 0,
      "costs": 0,
      "net_profit": 0,
      "cumulative_profit": 0,
      "roi_percent": 0
    }},
    "year_3": {{
      "revenue": 0,
      "costs": 0,
      "net_profit": 0,
      "cumulative_profit": 0,
      "roi_percent": 0
    }},
    "year_4": {{
      "revenue": 0,
      "costs": 0,
      "net_profit": 0,
      "cumulative_profit": 0,
      "roi_percent": 0
    }},
    "year_5": {{
      "revenue": 0,
      "costs": 0,
      "net_profit": 0,
      "cumulative_profit": 0,
      "roi_percent": 0
    }},
    "total_roi_percent": 0,
    "payback_period_months": 0
  }},
  "risk_assessment": {{
    "high_risks": ["risk 1", "risk 2"],
    "medium_risks": ["risk 1", "risk 2"],
    "low_risks": ["risk 1", "risk 2"],
    "mitigation_strategies": ["strategy 1", "strategy 2"]
  }},
  "competitive_analysis": {{
    "our_strengths": ["strength 1", "strength 2"],
    "potential_weaknesses": ["weakness 1", "weakness 2"],
    "win_probability": 0-100
  }},
  "effort_estimation": {{
    "total_person_months": 0,
    "total_person_hours": 0,
    "project_duration_months": 0,
    "phase_breakdown": {{
      "requirements_analysis": {{"hours": 0, "resources": 0}},
      "design": {{"hours": 0, "resources": 0}},
      "development": {{"hours": 0, "resources": 0}},
      "testing": {{"hours": 0, "resources": 0}},
      "deployment": {{"hours": 0, "resources": 0}},
      "training_documentation": {{"hours": 0, "resources": 0}}
    }}
  }},
  "recommendations": {{
    "should_bid": "YES / NO / CONDITIONAL",
    "key_action_items": ["action 1", "action 2"],
    "proposal_strategy": "strategic recommendations",
    "pricing_strategy": "pricing approach recommendations"
  }}
}}

Ensure all numeric values are realistic for IT industry standards. Base estimates on typical IT consulting rates ($100-250/hour depending on role), infrastructure costs, and industry benchmarks. Be thorough and analytical."""

    try:
        message = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=16000,
            temperature=0.3,
            messages=[
                {"role": "user", "content": prompt}
            ]
        )
        
        response_text = message.content[0].text
        
        # Extract JSON from response
        json_start = response_text.find('{')
        json_end = response_text.rfind('}') + 1
        json_str = response_text[json_start:json_end]
        
        return json.loads(json_str)
    
    except Exception as e:
        st.error(f"Error analyzing RFP: {str(e)}")
        return None

def display_results(results):
    """Display analysis results in a structured format"""
    
    # Executive Summary
    st.header("📋 Executive Summary")
    st.info(results['executive_summary'])
    
    # Key Metrics Row
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        feasibility = results['feasibility_analysis']['overall_feasibility_score']
        st.metric("Feasibility Score", f"{feasibility}%", 
                 delta="High" if feasibility >= 70 else "Low")
    
    with col2:
        win_prob = results['competitive_analysis']['win_probability']
        st.metric("Win Probability", f"{win_prob}%")
    
    with col3:
        roi = results['roi_5_year']['total_roi_percent']
        st.metric("5-Year ROI", f"{roi}%")
    
    with col4:
        recommendation = results['recommendations']['should_bid']
        color = "🟢" if recommendation == "YES" else "🔴" if recommendation == "NO" else "🟡"
        st.metric("Recommendation", f"{color} {recommendation}")
    
    # Tabs for detailed analysis
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "📊 RFP Details", 
        "✅ Feasibility", 
        "💰 Financial Analysis",
        "📈 TCO & ROI",
        "⚠️ Risks",
        "🎯 Recommendations"
    ])
    
    with tab1:
        st.subheader("RFP Information")
        details = results['rfp_details']
        
        col1, col2 = st.columns(2)
        with col1:
            st.write("**Project Name:**", details['project_name'])
            st.write("**Client:**", details['client_name'])
            st.write("**Timeline:**", details['timelines'])
        with col2:
            st.write("**Budget Mentioned:**", details['budget_mentioned'])
            st.write("**Scope:**", details['project_scope'])
        
        st.write("**Key Requirements:**")
        for req in details['key_requirements']:
            st.write(f"- {req}")
    
    with tab2:
        st.subheader("Feasibility Assessment")
        
        feas = results['feasibility_analysis']
        
        # Feasibility scores visualization
        fig = go.Figure(go.Bar(
            x=[feas['technical_feasibility']['score'], 
               feas['timeline_feasibility']['score'],
               feas['resource_feasibility']['score']],
            y=['Technical', 'Timeline', 'Resources'],
            orientation='h',
            marker=dict(color=['#1f77b4', '#ff7f0e', '#2ca02c'])
        ))
        fig.update_layout(title="Feasibility Scores", xaxis_title="Score (0-100)", height=300)
        st.plotly_chart(fig, use_container_width=True)
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.write("**Technical Feasibility**")
            st.write(f"Score: {feas['technical_feasibility']['score']}%")
            st.write(feas['technical_feasibility']['assessment'])
            st.write("**Challenges:**")
            for challenge in feas['technical_feasibility']['key_challenges']:
                st.write(f"- {challenge}")
        
        with col2:
            st.write("**Timeline Feasibility**")
            st.write(f"Score: {feas['timeline_feasibility']['score']}%")
            st.write(feas['timeline_feasibility']['assessment'])
            st.write("**Critical Path:**")
            for item in feas['timeline_feasibility']['critical_path_items']:
                st.write(f"- {item}")
        
        with col3:
            st.write("**Resource Feasibility**")
            st.write(f"Score: {feas['resource_feasibility']['score']}%")
            st.write(feas['resource_feasibility']['assessment'])
            st.write("**Team Composition:**")
            team = feas['resource_feasibility']['team_composition']
            for role, count in team.items():
                if count > 0:
                    st.write(f"- {role.replace('_', ' ').title()}: {count}")
    
    with tab3:
        st.subheader("Financial Analysis")
        
        fin = results['financial_analysis']
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.write("**Project Cost Breakdown**")
            costs = fin['estimated_project_cost']
            
            cost_data = {
                'Category': ['Labor', 'Infrastructure', 'Software', 'Third Party', 'Contingency'],
                'Amount': [
                    costs['labor_costs'],
                    costs['infrastructure_costs'],
                    costs['software_licenses'],
                    costs['third_party_services'],
                    costs['contingency_15_percent']
                ]
            }
            
            fig = px.pie(cost_data, values='Amount', names='Category', 
                        title='Cost Distribution')
            st.plotly_chart(fig, use_container_width=True)
            
            st.metric("Total Project Cost", f"${costs['total_project_cost']:,.2f}")
        
        with col2:
            st.write("**Revenue & Profitability**")
            rev = fin['revenue_projection']
            prof = fin['profitability']
            
            st.metric("Estimated Contract Value", f"${rev['contract_value_estimate']:,.2f}")
            st.metric("Gross Margin", f"{prof['gross_margin_percent']}%")
            st.metric("Net Profit Estimate", f"${prof['net_profit_estimate']:,.2f}")
            st.write(f"**Break-even:** {prof['break_even_timeline']}")
            
            st.write("**Assumptions:**")
            st.write(rev['assumptions'])
    
    with tab4:
        st.subheader("Total Cost of Ownership & ROI (5 Years)")
        
        # TCO Chart
        tco = results['tco_5_year']
        years = ['Year 1', 'Year 2', 'Year 3', 'Year 4', 'Year 5']
        tco_values = [
            tco['year_1']['total'],
            tco['year_2']['total'],
            tco['year_3']['total'],
            tco['year_4']['total'],
            tco['year_5']['total']
        ]
        
        fig_tco = go.Figure()
        fig_tco.add_trace(go.Bar(name='TCO', x=years, y=tco_values, marker_color='indianred'))
        fig_tco.update_layout(title='Total Cost of Ownership (5 Years)', 
                             yaxis_title='Cost ($)', height=400)
        st.plotly_chart(fig_tco, use_container_width=True)
        
        st.metric("Total 5-Year TCO", f"${tco['total_5_year_tco']:,.2f}")
        
        # ROI Chart
        roi = results['roi_5_year']
        roi_values = [
            roi['year_1']['roi_percent'],
            roi['year_2']['roi_percent'],
            roi['year_3']['roi_percent'],
            roi['year_4']['roi_percent'],
            roi['year_5']['roi_percent']
        ]
        
        cumulative_profit = [
            roi['year_1']['cumulative_profit'],
            roi['year_2']['cumulative_profit'],
            roi['year_3']['cumulative_profit'],
            roi['year_4']['cumulative_profit'],
            roi['year_5']['cumulative_profit']
        ]
        
        fig_roi = go.Figure()
        fig_roi.add_trace(go.Scatter(name='ROI %', x=years, y=roi_values, 
                                     mode='lines+markers', line=dict(color='green', width=3)))
        fig_roi.add_trace(go.Bar(name='Cumulative Profit', x=years, y=cumulative_profit, 
                                marker_color='lightgreen', opacity=0.6))
        fig_roi.update_layout(title='Return on Investment (5 Years)', 
                             yaxis_title='ROI % / Profit ($)', height=400)
        st.plotly_chart(fig_roi, use_container_width=True)
        
        col1, col2 = st.columns(2)
        with col1:
            st.metric("Total 5-Year ROI", f"{roi['total_roi_percent']}%")
        with col2:
            st.metric("Payback Period", f"{roi['payback_period_months']} months")
        
        # Detailed year-by-year table
        st.subheader("Year-by-Year Breakdown")
        
        yearly_data = []
        for year in range(1, 6):
            year_key = f'year_{year}'
            yearly_data.append({
                'Year': year,
                'Revenue': f"${roi[year_key]['revenue']:,.0f}",
                'Costs': f"${roi[year_key]['costs']:,.0f}",
                'Net Profit': f"${roi[year_key]['net_profit']:,.0f}",
                'Cumulative Profit': f"${roi[year_key]['cumulative_profit']:,.0f}",
                'ROI %': f"{roi[year_key]['roi_percent']}%"
            })
        
        st.dataframe(yearly_data, use_container_width=True)
    
    with tab5:
        st.subheader("Risk Assessment")
        
        risks = results['risk_assessment']
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.write("**🔴 High Risks**")
            for risk in risks['high_risks']:
                st.warning(risk)
        
        with col2:
            st.write("**🟡 Medium Risks**")
            for risk in risks['medium_risks']:
                st.info(risk)
        
        with col3:
            st.write("**🟢 Low Risks**")
            for risk in risks['low_risks']:
                st.success(risk)
        
        st.write("**Mitigation Strategies:**")
        for strategy in risks['mitigation_strategies']:
            st.write(f"✓ {strategy}")
    
    with tab6:
        st.subheader("Recommendations & Action Items")
        
        rec = results['recommendations']
        comp = results['competitive_analysis']
        effort = results['effort_estimation']
        
        # Decision
        if rec['should_bid'] == "YES":
            st.success(f"✅ **RECOMMENDATION: {rec['should_bid']}** - Proceed with bidding")
        elif rec['should_bid'] == "NO":
            st.error(f"❌ **RECOMMENDATION: {rec['should_bid']}** - Do not pursue this RFP")
        else:
            st.warning(f"⚠️ **RECOMMENDATION: {rec['should_bid']}** - Proceed with caution")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.write("**Our Competitive Strengths:**")
            for strength in comp['our_strengths']:
                st.write(f"✓ {strength}")
            
            st.write("**Potential Weaknesses:**")
            for weakness in comp['potential_weaknesses']:
                st.write(f"⚠ {weakness}")
        
        with col2:
            st.write("**Effort Estimation:**")
            st.write(f"- **Total Person-Months:** {effort['total_person_months']}")
            st.write(f"- **Total Person-Hours:** {effort['total_person_hours']:,}")
            st.write(f"- **Project Duration:** {effort['project_duration_months']} months")
            
            st.write("**Phase Breakdown:**")
            for phase, details in effort['phase_breakdown'].items():
                st.write(f"- {phase.replace('_', ' ').title()}: {details['hours']} hrs ({details['resources']} resources)")
        
        st.write("**Key Action Items:**")
        for action in rec['key_action_items']:
            st.write(f"📌 {action}")
        
        st.write("**Proposal Strategy:**")
        st.info(rec['proposal_strategy'])
        
        st.write("**Pricing Strategy:**")
        st.info(rec['pricing_strategy'])

# Main App
st.title("🤖 IT RFP Analyzer powered by Claude AI")
st.markdown("Upload your RFP documents and get comprehensive feasibility, TCO, ROI, and profitability analysis")

# Sidebar for API key
with st.sidebar:
    st.header("⚙️ Configuration")
    api_key = st.text_input("Anthropic API Key", type="password", 
                            help="Enter your Anthropic API key")
    
    st.markdown("---")
    st.markdown("### About")
    st.markdown("""
    This application analyzes IT RFPs using Claude AI to provide:
    - Feasibility assessment
    - Financial analysis
    - 5-year TCO & ROI projections
    - Risk assessment
    - Effort estimation
    - Bid/No-bid recommendations
    """)

# File upload section
st.header("📁 Upload RFP Documents")

uploaded_files = st.file_uploader(
    "Upload RFP documents (PDF, Word, Excel)",
    type=['pdf', 'docx', 'doc', 'xlsx', 'xls'],
    accept_multiple_files=True,
    help="Upload all relevant RFP documents including requirements, SOW, pricing sheets, etc."
)

additional_context = st.text_area(
    "Additional Context (Optional)",
    placeholder="Add any additional information like your company's capabilities, constraints, pricing guidelines, etc.",
    height=100
)

# Analysis button
if st.button("🚀 Analyze RFP", type="primary", disabled=not uploaded_files or not api_key):
    if not api_key:
        st.error("Please enter your Anthropic API key in the sidebar")
    elif not uploaded_files:
        st.error("Please upload at least one RFP document")
    else:
        with st.spinner("Extracting content from documents..."):
            # Extract text from all uploaded files
            all_content = ""
            
            for uploaded_file in uploaded_files:
                file_extension = uploaded_file.name.split('.')[-1].lower()
                
                try:
                    if file_extension == 'pdf':
                        content = extract_text_from_pdf(uploaded_file)
                    elif file_extension in ['docx', 'doc']:
                        content = extract_text_from_docx(uploaded_file)
                    elif file_extension in ['xlsx', 'xls']:
                        content = extract_text_from_excel(uploaded_file)
                    else:
                        st.warning(f"Unsupported file type: {uploaded_file.name}")
                        continue
                    
                    all_content += f"\n\n--- Document: {uploaded_file.name} ---\n\n{content}"
                    st.success(f"✓ Extracted content from {uploaded_file.name}")
                
                except Exception as e:
                    st.error(f"Error processing {uploaded_file.name}: {str(e)}")
        
        with st.spinner("Analyzing RFP with Claude AI... This may take a minute..."):
            results = analyze_rfp_with_claude(api_key, all_content, additional_context)
            
            if results:
                st.session_state.analysis_results = results
                st.session_state.analysis_complete = True
                st.success("✅ Analysis complete!")
                st.rerun()

# Display results if analysis is complete
if st.session_state.analysis_complete and st.session_state.analysis_results:
    display_results(st.session_state.analysis_results)
    
    # Download report button
    if st.button("📥 Download Full Report (JSON)"):
        json_str = json.dumps(st.session_state.analysis_results, indent=2)
        st.download_button(
            label="Download JSON Report",
            data=json_str,
            file_name=f"rfp_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
            mime="application/json"
        )
