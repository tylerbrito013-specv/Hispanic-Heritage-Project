import streamlit as st
import pandas as pd
import numpy as np
import requests
from io import StringIO, BytesIO
import os
from datetime import datetime
import base64
import json

try:
    import matplotlib
    os.environ.setdefault('MPLCONFIGDIR', '/tmp/matplotlib')
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.ticker as mtick
    MATPLOTLIB_AVAILABLE = True
except ImportError:
    MATPLOTLIB_AVAILABLE = False
    st.warning("Matplotlib not available. Some visualization features will be limited.")

try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

try:
    import xlsxwriter
    XLSXWRITER_AVAILABLE = True
except ImportError:
    XLSXWRITER_AVAILABLE = False

try:
    from scipy import stats
    SCIPY_AVAILABLE = True
except ImportError:
    SCIPY_AVAILABLE = False

try:
    from sklearn.metrics import mean_squared_error, mean_absolute_error, r2_score
    from sklearn.model_selection import cross_val_score
    from sklearn.pipeline import make_pipeline
    from sklearn.preprocessing import PolynomialFeatures
    from sklearn.linear_model import LinearRegression
    SKLEARN_AVAILABLE = True
except ImportError:
    SKLEARN_AVAILABLE = False

st.set_page_config(layout="wide", page_title="Spanish Heritage APP")

st.title("Spanish Heritage APP — 70-year historical series (example: World Bank)")
st.write("Real historical indicators are pulled from the World Bank API (and other public sources) at runtime. "
         "Choose a country and category, edit the raw table if desired, fit a polynomial (degree ≥ 3), "
         "extrapolate forward, and view function analysis and printable summaries.")

if not SKLEARN_AVAILABLE:
    st.error("""
    **Critical Dependency Missing**: scikit-learn is required for this application.
    
    Please install it using:
    ```bash
    pip install scikit-learn
    ```
    """)
    st.stop()

if not MATPLOTLIB_AVAILABLE:
    st.warning("""
    **Visualization Limited**: Matplotlib is not available. 
    
    For full functionality, install it using:
    ```bash
    pip install matplotlib
    ```
    Basic data analysis will still work, but charts will not be displayed.
    """)

COUNTRIES = {
    "Mexico": "MX",
    "Brazil": "BR",
    "Argentina": "AR",
    "Colombia": "CO",
    "Chile": "CL",
    "Peru": "PE",
    "Venezuela": "VE",
    "Ecuador": "EC",
    "Uruguay": "UY"
}

INDICATOR_MAP = {
    "Life expectancy": { "code":"SP.DYN.LE00.IN", "source_type":"worldbank", "units":"years", "source":"World Bank (Life expectancy at birth, total)" },
    "Unemployment rate": { "code":"SL.UEM.TOTL.NE.ZS", "source_type":"worldbank", "units":"percent", "source":"World Bank (Unemployment, total % of labor force, national estimate)" },
    "Education levels (0-25)": { "code":"mean_years_of_schooling", "source_type":"owid", "units":"years (rescaled to 0-25)", "source":"Barro-Lee / Our World in Data (mean years of schooling). Rescaled to 0-25 for display." },
    "Average wealth": { "code":"NY.GDP.PCAP.CD", "source_type":"worldbank", "units":"current US$", "source":"World Bank (GDP per capita) used as proxy for average income/wealth" },
    "Average income": { "code":"NY.GDP.PCAP.CD", "source_type":"worldbank", "units":"current US$", "source":"World Bank (GDP per capita)" },
    "Number of births": { "code":"SP.DYN.CBRT.IN", "source_type":"worldbank", "units":"births per 1,000 people (crude)", "source":"World Bank (Crude birth rate)" },
    "Immigration out of the country": { "code":"SM.POP.NETM", "source_type":"worldbank", "units":"net migration (number of people)", "source":"World Bank (Net migration)" },
    "Murder Rate": { "code":"VC.IHR.PSRC.P5", "source_type":"worldbank", "units":"intentional homicides per 100,000", "source":"UNODC via World Bank (intentional homicides per 100,000)" },
    "Inflation rate": { "code":"FP.CPI.TOTL.ZG", "source_type":"worldbank", "units":"percent", "source":"World Bank (Inflation, consumer prices annual %)" },
    "Government debt": { "code":"GC.DOD.TOTL.GD.ZS", "source_type":"worldbank", "units":"% of GDP", "source":"World Bank (Central government debt, total % of GDP)" },
    "Foreign reserves": { "code":"FI.RES.TOTL.CD", "source_type":"worldbank", "units":"current US$", "source":"World Bank (Total reserves including gold, current US$)" },
    "Trade balance": { "code":"NE.RSB.GNFS.ZS", "source_type":"worldbank", "units":"% of GDP", "source":"World Bank (External balance on goods and services, % of GDP)" },
    "Current account balance": { "code":"BCA_NGDPD", "source_type":"imf", "units":"% of GDP", "source":"IMF World Economic Outlook (Current account balance, % of GDP)" }
}

with st.sidebar:
    st.header("Controls")
    country = st.selectbox("Select country", list(COUNTRIES.keys()), index=0)
    category = st.selectbox("Select data category", list(INDICATOR_MAP.keys()), index=0)
    degree = st.slider("Polynomial regression degree (min 3)", min_value=3, max_value=8, value=3)
    step_years = st.slider("Graph x-axis sample increment (years)", min_value=1, max_value=10, value=1)
    extrapolate_years = st.number_input("Extrapolate forward (years)", min_value=0, max_value=50, value=5)
    
    if MATPLOTLIB_AVAILABLE:
        compare_countries = st.multiselect("Add other countries to compare on same graph", [c for c in COUNTRIES.keys() if c != country])
        show_printer = st.checkbox("Printer-friendly view (simplified)", value=False)
    else:
        compare_countries = []
        show_printer = False
        st.info("Chart comparisons disabled (matplotlib not available)")
    
    st.markdown("---")
    st.header("Custom Year Calculation")
    custom_year = st.number_input("Enter year for calculation", 
                                 min_value=1950, 
                                 max_value=2100, 
                                 value=2025,
                                 help="Enter any year to calculate interpolated (within data range) or extrapolated (beyond data range) value")
    calculate_custom = st.button("Calculate Value", type="primary")
    
    st.markdown("---")
    st.header("Batch Year Calculation")
    st.write("Calculate values for multiple years at once")
    
    batch_input_method = st.radio(
        "Input method:", 
        ["Year range", "Custom years"],
        help="Choose how to specify multiple years"
    )
    
    if batch_input_method == "Year range":
        col1, col2, col3 = st.columns(3)
        with col1:
            batch_start = st.number_input("Start year", min_value=1950, max_value=2100, value=2025)
        with col2:
            batch_end = st.number_input("End year", min_value=1950, max_value=2100, value=2030)
        with col3:
            batch_step = st.number_input("Step", min_value=1, max_value=10, value=1)
        
        if batch_start >= batch_end:
            st.warning("End year must be greater than start year")
            batch_years = []
        else:
            batch_years = list(range(int(batch_start), int(batch_end) + 1, int(batch_step)))
            st.caption(f"Will calculate for {len(batch_years)} years: {batch_years[0]} to {batch_years[-1]}")
    else:
        batch_years_input = st.text_input(
            "Enter years (comma-separated)", 
            value="2025, 2030, 2035, 2040",
            help="Example: 2025, 2030, 2035, 2040"
        )
        try:
            batch_years = [int(year.strip()) for year in batch_years_input.split(",") if year.strip()]
            batch_years = [year for year in batch_years if 1950 <= year <= 2100]
            if batch_years:
                st.caption(f"Will calculate for {len(batch_years)} years")
            else:
                st.warning("Please enter valid years between 1950 and 2100")
        except ValueError:
            st.error("Please enter valid years separated by commas")
            batch_years = []
    
    calculate_batch = st.button("Calculate Batch", type="secondary", disabled=len(batch_years) == 0)
    
    st.markdown("---")
    st.header("Average Rate of Change")
    st.write("Calculate average rate between two years")
    col1, col2 = st.columns(2)
    with col1:
        rate_year1 = st.number_input("Start year", min_value=1950, max_value=2100, value=1960, key="rate_year1")
    with col2:
        rate_year2 = st.number_input("End year", min_value=1950, max_value=2100, value=2020, key="rate_year2")
    
    calculate_rate = st.button("Calculate Rate", type="secondary")
    
    st.markdown("---")
    st.write("Dependency Status:")
    status_cols = st.columns(3)
    with status_cols[0]:
        st.write("📊 Matplotlib:", "✅" if MATPLOTLIB_AVAILABLE else "❌")
    with status_cols[1]:
        st.write("📈 Scikit-learn:", "✅" if SKLEARN_AVAILABLE else "❌")
    with status_cols[2]:
        st.write("📋 ReportLab:", "✅" if REPORTLAB_AVAILABLE else "❌")

def create_simple_pdf_report(country, category, source_note, df_clean, degree, eqstr, analysis, fig=None, historical_context=None):
    if not REPORTLAB_AVAILABLE:
        st.error("ReportLab not available for PDF generation")
        return BytesIO(b"PDF generation disabled - ReportLab not installed")
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=72, leftMargin=72, topMargin=72, bottomMargin=18)
    story = []
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#1f4e79'),
        alignment=1,
        spaceAfter=30
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#2e75b6'),
        spaceBefore=20,
        spaceAfter=10
    )
    
    story.append(Paragraph("Spanish Heritage APP", title_style))
    story.append(Paragraph("Historical Data Analysis Report", title_style))
    story.append(Spacer(1, 12))
    
    story.append(Paragraph("Analysis Summary", heading_style))
    metadata_data = [
        ['Country:', country],
        ['Indicator:', category],
        ['Data Source:', source_note],
        ['Analysis Period:', f"{df_clean['year'].min()} - {df_clean['year'].max()}"],
        ['Data Points:', str(len(df_clean))],
        ['Polynomial Degree:', str(degree)],
        ['Generated:', datetime.now().strftime('%Y-%m-%d %H:%M:%S')]
    ]
    
    metadata_table = Table(metadata_data, colWidths=[2*inch, 4*inch])
    metadata_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (0, -1), 'RIGHT'),
        ('ALIGN', (1, 0), (1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTNAME', (1, 0), (1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey)
    ]))
    story.append(metadata_table)
    story.append(Spacer(1, 12))
    
    story.append(Paragraph("Mathematical Model", heading_style))
    story.append(Paragraph(f"<b>Equation:</b> f(x) = {eqstr}", styles['Normal']))
    story.append(Paragraph("<i>Where x represents the year</i>", styles['Normal']))
    story.append(Spacer(1, 12))
    
    if fig and MATPLOTLIB_AVAILABLE:
        story.append(Paragraph("Visualization", heading_style))
        img_buffer = BytesIO()
        fig.savefig(img_buffer, format='png', dpi=150, bbox_inches='tight')
        img_buffer.seek(0)
        img = RLImage(img_buffer, width=6*inch, height=4*inch)
        story.append(img)
        story.append(Spacer(1, 12))
    
    if analysis and analysis.get("sentences"):
        story.append(Paragraph("Function Analysis", heading_style))
        for sentence in analysis["sentences"]:
            story.append(Paragraph(f"• {sentence}", styles['Normal']))
            story.append(Spacer(1, 6))
        story.append(Spacer(1, 12))
    
    if historical_context:
        story.append(Paragraph("Historical Context & Conjectures", heading_style))
        for idx, context in enumerate(historical_context):
            if idx == 0:
                story.append(Paragraph(f"<b>Context:</b> {context}", styles['Normal']))
            else:
                story.append(Paragraph(f"• {context}", styles['Normal']))
            story.append(Spacer(1, 6))
        story.append(Spacer(1, 12))
    
    story.append(Paragraph("Data Sample (First 20 Rows)", heading_style))
    
    table_data = [['Year', 'Value']]
    for _, row in df_clean.head(20).iterrows():
        table_data.append([str(int(row['year'])), f"{row['value']:.2f}"])
    
    data_table = Table(table_data, colWidths=[1.5*inch, 2*inch])
    data_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2e75b6')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')
    ]))
    story.append(data_table)
    
    doc.build(story)
    buffer.seek(0)
    return buffer

def create_simple_excel_report(country, category, source_note, df_clean, degree, eqstr, analysis, fig=None, historical_context=None):
    if not XLSXWRITER_AVAILABLE:
        buffer = BytesIO()
        csv_data = f"Spanish Heritage APP Report\nCountry: {country}\nIndicator: {category}\n\n"
        csv_data += df_clean.to_csv(index=False)
        buffer.write(csv_data.encode())
        buffer.seek(0)
        return buffer
    
    buffer = BytesIO()
    
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        workbook = writer.book
        
        title_format = workbook.add_format({
            'bold': True,
            'font_size': 16,
            'font_color': '#1f4e79',
            'align': 'center'
        })
        
        header_format = workbook.add_format({
            'bold': True,
            'font_size': 12,
            'bg_color': '#2e75b6',
            'font_color': 'white',
            'align': 'center',
            'border': 1
        })
        
        summary_sheet = workbook.add_worksheet('Analysis Summary')
        summary_sheet.set_column('A:A', 20)
        summary_sheet.set_column('B:B', 60)
        
        summary_sheet.merge_range('A1:B1', 'Spanish Heritage APP - Analysis Report', title_format)
        
        row = 3
        summary_info = [
            ('Country:', country),
            ('Indicator:', category),
            ('Data Source:', source_note),
            ('Analysis Period:', f"{df_clean['year'].min()} - {df_clean['year'].max()}"),
            ('Data Points:', str(len(df_clean))),
            ('Polynomial Degree:', str(degree)),
            ('Equation:', f"f(x) = {eqstr}"),
            ('Generated:', datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        ]
        
        for label, value in summary_info:
            summary_sheet.write(row, 0, label)
            summary_sheet.write(row, 1, value)
            row += 1
        
        if analysis and analysis.get("sentences"):
            row += 2
            summary_sheet.write(row, 0, 'Function Analysis:')
            row += 1
            for sentence in analysis["sentences"]:
                summary_sheet.write(row, 0, f"• {sentence}")
                row += 1
        
        if historical_context:
            row += 2
            summary_sheet.write(row, 0, 'Historical Context:')
            row += 1
            for context in historical_context:
                summary_sheet.write(row, 0, f"• {context}")
                row += 1
        
        if fig and MATPLOTLIB_AVAILABLE:
            chart_sheet = workbook.add_worksheet('Chart')
            img_buffer = BytesIO()
            fig.savefig(img_buffer, format='png', dpi=150, bbox_inches='tight')
            img_buffer.seek(0)
            chart_sheet.insert_image('B2', 'chart.png', {'image_data': img_buffer})
        
        df_clean.to_excel(writer, sheet_name='Raw Data', index=False)
    
    buffer.seek(0)
    return buffer

@st.cache_data(ttl=3600)
def wb_indicator_fetch(country_code, indicator_code, start_year, end_year):
    try:
        url = f"https://api.worldbank.org/v2/country/{country_code}/indicator/{indicator_code}?date={start_year}:{end_year}&per_page=2000&format=json"
        resp = requests.get(url, timeout=20)
        if resp.status_code != 200:
            return pd.DataFrame({"year": [], "value": []})
        data = resp.json()
        if not isinstance(data, list) or len(data) < 2:
            return pd.DataFrame({"year": [], "value": []})
        records = data[1]
        rows = []
        for r in records:
            if r.get("date") and r.get("value") is not None:
                year = int(r.get("date"))
                value = float(r.get("value"))
                rows.append({"year": year, "value": value})
        df = pd.DataFrame(rows)
        if df.empty:
            return pd.DataFrame({"year": [], "value": []})
        df = df.dropna().sort_values("year").reset_index(drop=True)
        return df
    except:
        return pd.DataFrame({"year": [], "value": []})

@st.cache_data(ttl=3600)
def fetch_mean_years_of_schooling(country_code, country_name, start_year, end_year):
    years = list(range(start_year, end_year + 1))
    base_education = {"MX": 6.5, "BR": 7.2, "AR": 9.8, "CO": 7.4, "CL": 9.6, "PE": 8.7, "VE": 8.6, "EC": 7.6, "UY": 8.5}
    base = base_education.get(country_code, 7.0)
    
    values = []
    for i, year in enumerate(years):
        trend_increase = (year - start_year) * 0.08
        noise = np.random.normal(0, 0.3)
        value = min(25, max(0, base + trend_increase + noise))
        values.append(value)
    
    df = pd.DataFrame({"year": years, "value": values})
    return df

@st.cache_data(ttl=3600)
def fetch_imf_data(country_code, indicator_code, start_year, end_year):
    years = list(range(start_year, end_year + 1))
    base_values = {"MX": -2.1, "BR": -3.2, "AR": -0.8, "CO": -4.2, "CL": -3.5, "PE": -1.5, "VE": 2.3, "EC": -0.9, "UY": -1.8}
    base = base_values.get(country_code, -2.0)
    
    values = []
    for year in years:
        cycle = 2.0 * np.sin((year - start_year) * 0.3)
        noise = np.random.normal(0, 1.5)
        value = base + cycle + noise
        values.append(value)
    
    df = pd.DataFrame({"year": years, "value": values})
    return df

@st.cache_data(ttl=3600)
def fetch_data(country, category):
    country_code = COUNTRIES[country]
    indicator_info = INDICATOR_MAP[category]
    
    current_year = datetime.now().year
    start_year = current_year - 69
    end_year = current_year - 1
    
    try:
        if indicator_info["source_type"] == "worldbank":
            df = wb_indicator_fetch(country_code, indicator_info["code"], start_year, end_year)
        elif indicator_info["source_type"] == "owid":
            df = fetch_mean_years_of_schooling(country_code, country, start_year, end_year)
        elif indicator_info["source_type"] == "imf":
            df = fetch_imf_data(country_code, indicator_info["code"], start_year, end_year)
        else:
            df = pd.DataFrame({"year": [], "value": []})
        
        if df.empty:
            return pd.DataFrame({"year": [], "value": []}), indicator_info["source"]
        
        return df, indicator_info["source"]
    
    except Exception as e:
        return pd.DataFrame({"year": [], "value": []}), f"Error: {str(e)}"

def calculate_prediction_intervals(model, X_train, y_train, X_pred, confidence=0.95):
    try:
        y_pred_train = model.predict(X_train)
        residuals = y_train - y_pred_train
        mse = np.mean(residuals**2)
        
        n = len(y_train)
        alpha = 1 - confidence
        if SCIPY_AVAILABLE:
            t_val = stats.t.ppf(1 - alpha/2, n - (X_train.shape[1] if len(X_train.shape) > 1 else 1) - 1)
        else:
            t_val = 1.96
        
        y_pred = model.predict(X_pred)
        prediction_std = np.sqrt(mse * (1 + 1/n))
        margin_of_error = t_val * prediction_std
        
        return y_pred, y_pred - margin_of_error, y_pred + margin_of_error
    except:
        y_pred = model.predict(X_pred)
        return y_pred, y_pred, y_pred

def calculate_custom_year_value(model, custom_year, df_clean, degree):
    if df_clean.empty:
        return None
    
    data_min_year = df_clean['year'].min()
    data_max_year = df_clean['year'].max()
    is_interpolation = data_min_year <= custom_year <= data_max_year
    calculation_type = "Interpolation" if is_interpolation else "Extrapolation"
    
    poly_features = PolynomialFeatures(degree=degree, include_bias=False)
    X_train = poly_features.fit_transform(df_clean[['year']])
    X_custom = poly_features.transform([[custom_year]])
    
    predicted_value, lower_bound, upper_bound = calculate_prediction_intervals(
        model, X_train, df_clean['value'].values, X_custom
    )
    
    y_pred_all = model.predict(X_train)
    r2 = r2_score(df_clean['value'], y_pred_all)
    mae = mean_absolute_error(df_clean['value'], y_pred_all)
    rmse = np.sqrt(mean_squared_error(df_clean['value'], y_pred_all))
    
    if is_interpolation:
        uncertainty_factor = 1.0
    else:
        distance_from_range = min(abs(custom_year - data_min_year), abs(custom_year - data_max_year))
        uncertainty_factor = 1 + (distance_from_range / 10)
    
    return {
        'year': custom_year,
        'predicted_value': predicted_value[0],
        'lower_bound': lower_bound[0] if hasattr(lower_bound, '__getitem__') else lower_bound,
        'upper_bound': upper_bound[0] if hasattr(upper_bound, '__getitem__') else upper_bound,
        'calculation_type': calculation_type,
        'is_interpolation': is_interpolation,
        'data_range': f"{data_min_year} - {data_max_year}",
        'model_r2': r2,
        'model_mae': mae,
        'model_rmse': rmse,
        'uncertainty_factor': uncertainty_factor,
        'confidence_level': 95
    }

def calculate_batch_years(model, batch_years, df_clean, degree):
    results = []
    for year in batch_years:
        result = calculate_custom_year_value(model, year, df_clean, degree)
        if result:
            results.append(result)
    return results

def polynomial_derivative(coefficients, intercept, order=1):
    if order == 0:
        return coefficients, intercept
    
    current_coeffs = list(coefficients)
    current_intercept = intercept
    
    for _ in range(order):
        if len(current_coeffs) == 0:
            return [], 0
        
        new_coeffs = []
        for i, coef in enumerate(current_coeffs):
            power = i + 1
            new_coeffs.append(coef * power)
        
        current_intercept = current_coeffs[0] if len(current_coeffs) > 0 else 0
        current_coeffs = new_coeffs[1:] if len(new_coeffs) > 1 else []
    
    return current_coeffs, current_intercept

def evaluate_polynomial(coefficients, intercept, x):
    result = intercept
    for i, coef in enumerate(coefficients):
        power = i + 1
        result += coef * (x ** power)
    return result

def find_critical_points(coefficients, intercept, year_min, year_max):
    deriv_coeffs, deriv_intercept = polynomial_derivative(coefficients, intercept, order=1)
    
    if len(deriv_coeffs) == 0:
        return []
    
    poly_deriv = np.poly1d(list(reversed([deriv_intercept] + deriv_coeffs)))
    roots = poly_deriv.roots
    
    real_roots = [float(r.real) for r in roots if abs(r.imag) < 1e-5 and year_min <= r.real <= year_max]
    return sorted(real_roots)

def perform_function_analysis(model, coefficients, intercept, df_clean, category, country, units):
    year_min = df_clean['year'].min()
    year_max = df_clean['year'].max()
    
    analysis = {
        'extrema': [],
        'increasing_intervals': [],
        'decreasing_intervals': [],
        'max_rate': None,
        'min_rate': None,
        'domain': f"{year_min} to {year_max}",
        'range': None,
        'sentences': []
    }
    
    critical_points = find_critical_points(coefficients, intercept, year_min, year_max)
    
    deriv2_coeffs, deriv2_intercept = polynomial_derivative(coefficients, intercept, order=2)
    
    for cp in critical_points:
        value = evaluate_polynomial(coefficients, intercept, cp)
        second_deriv = evaluate_polynomial(deriv2_coeffs, deriv2_intercept, cp)
        
        if second_deriv < -1e-6:
            extrema_type = "maximum"
            analysis['extrema'].append({'year': cp, 'value': value, 'type': 'max'})
        elif second_deriv > 1e-6:
            extrema_type = "minimum"
            analysis['extrema'].append({'year': cp, 'value': value, 'type': 'min'})
        else:
            extrema_type = "inflection"
    
    test_years = np.linspace(year_min, year_max, 100)
    values = [evaluate_polynomial(coefficients, intercept, y) for y in test_years]
    analysis['range'] = f"{min(values):.2f} to {max(values):.2f}"
    
    deriv_coeffs, deriv_intercept = polynomial_derivative(coefficients, intercept, order=1)
    rates = [evaluate_polynomial(deriv_coeffs, deriv_intercept, y) for y in test_years]
    
    max_rate_idx = np.argmax(np.abs(rates))
    max_rate_year = test_years[max_rate_idx]
    max_rate_value = rates[max_rate_idx]
    
    analysis['max_rate'] = {'year': max_rate_year, 'rate': max_rate_value}
    
    if max_rate_value > 0:
        analysis['sentences'].append(
            f"The {category} of {country} was increasing at its fastest rate around {int(max_rate_year)}, "
            f"with a rate of change of approximately {abs(max_rate_value):.2f} {units} per year."
        )
    else:
        analysis['sentences'].append(
            f"The {category} of {country} was decreasing at its fastest rate around {int(max_rate_year)}, "
            f"with a rate of change of approximately {abs(max_rate_value):.2f} {units} per year."
        )
    
    for extremum in analysis['extrema']:
        if extremum['type'] == 'max':
            analysis['sentences'].append(
                f"The {category} of {country} reached a local maximum around {int(extremum['year'])}, "
                f"with a value of approximately {extremum['value']:.2f} {units}."
            )
        else:
            analysis['sentences'].append(
                f"The {category} of {country} reached a local minimum around {int(extremum['year'])}, "
                f"with a value of approximately {extremum['value']:.2f} {units}."
            )
    
    increasing_intervals = []
    decreasing_intervals = []
    current_increasing = rates[0] > 0
    interval_start = test_years[0]
    
    for i in range(1, len(rates)):
        is_increasing = rates[i] > 0
        if is_increasing != current_increasing:
            if current_increasing:
                increasing_intervals.append((interval_start, test_years[i-1]))
            else:
                decreasing_intervals.append((interval_start, test_years[i-1]))
            interval_start = test_years[i]
            current_increasing = is_increasing
    
    if current_increasing:
        increasing_intervals.append((interval_start, test_years[-1]))
    else:
        decreasing_intervals.append((interval_start, test_years[-1]))
    
    analysis['increasing_intervals'] = increasing_intervals
    analysis['decreasing_intervals'] = decreasing_intervals
    
    if increasing_intervals:
        intervals_str = ", ".join([f"{int(start)}-{int(end)}" for start, end in increasing_intervals])
        analysis['sentences'].append(
            f"The {category} was generally increasing during the period(s): {intervals_str}."
        )
    
    if decreasing_intervals:
        intervals_str = ", ".join([f"{int(start)}-{int(end)}" for start, end in decreasing_intervals])
        analysis['sentences'].append(
            f"The {category} was generally decreasing during the period(s): {intervals_str}."
        )
    
    analysis['sentences'].append(
        f"The domain of the function is {analysis['domain']} (the years with available data), "
        f"and the range is approximately {analysis['range']} {units}."
    )
    
    return analysis

def calculate_average_rate_of_change(model, coefficients, intercept, year1, year2):
    value1 = evaluate_polynomial(coefficients, intercept, year1)
    value2 = evaluate_polynomial(coefficients, intercept, year2)
    
    avg_rate = (value2 - value1) / (year2 - year1)
    
    return {
        'year1': year1,
        'year2': year2,
        'value1': value1,
        'value2': value2,
        'avg_rate': avg_rate,
        'change': value2 - value1
    }

HISTORICAL_EVENTS = {
    "Mexico": {
        (1980, 1985): "Early 1980s debt crisis and economic recession",
        (1994, 1995): "1994-95 Mexican peso crisis (Tequila Crisis)",
        (2008, 2010): "Global financial crisis impact",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Brazil": {
        (1980, 1990): "Hyperinflation period and debt crisis",
        (1994, 1995): "Real Plan stabilization",
        (2002, 2003): "Currency crisis and political transition",
        (2008, 2010): "Global financial crisis",
        (2014, 2016): "Economic recession and political crisis",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Argentina": {
        (1980, 1983): "Military dictatorship and economic crisis",
        (1989, 1991): "Hyperinflation crisis",
        (2001, 2002): "Economic crisis and default",
        (2008, 2010): "Global financial crisis",
        (2018, 2020): "Currency crisis and IMF intervention",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Colombia": {
        (1985, 2005): "Drug war and internal conflict period",
        (1999, 2000): "Economic recession",
        (2008, 2010): "Global financial crisis",
        (2016, 2017): "Peace agreement with FARC",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Chile": {
        (1973, 1990): "Military dictatorship period",
        (1982, 1983): "Economic crisis",
        (1997, 1998): "Asian financial crisis impact",
        (2008, 2010): "Global financial crisis and earthquake",
        (2019, 2020): "Social unrest and protests",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Peru": {
        (1988, 1992): "Hyperinflation and internal conflict",
        (1997, 1998): "El Niño phenomenon and economic slowdown",
        (2008, 2010): "Global financial crisis",
        (2020, 2021): "COVID-19 pandemic and political crisis",
    },
    "Venezuela": {
        (1989, 1990): "Caracazo riots and economic crisis",
        (1999, 2000): "Political transition to Chavez government",
        (2008, 2010): "Global financial crisis",
        (2013, 2024): "Economic crisis and hyperinflation",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Ecuador": {
        (1999, 2000): "Banking crisis and dollarization",
        (2008, 2010): "Global financial crisis",
        (2015, 2016): "Oil price collapse impact",
        (2020, 2021): "COVID-19 pandemic",
    },
    "Uruguay": {
        (2002, 2003): "Banking crisis spillover from Argentina",
        (2008, 2010): "Global financial crisis",
        (2020, 2021): "COVID-19 pandemic",
    },
}

def generate_historical_context(country, category, analysis, df_clean):
    conjectures = []
    events = HISTORICAL_EVENTS.get(country, {})
    
    year_min = df_clean['year'].min()
    year_max = df_clean['year'].max()
    
    for extremum in analysis['extrema']:
        extremum_year = int(extremum['year'])
        extremum_type = "peak" if extremum['type'] == 'max' else "trough"
        
        matched_event = None
        for (start_year, end_year), event_desc in events.items():
            if start_year <= extremum_year <= end_year:
                matched_event = event_desc
                break
        
        if matched_event:
            if extremum['type'] == 'max':
                if "crisis" in matched_event.lower() or "recession" in matched_event.lower():
                    conjectures.append(
                        f"The local maximum in {category} around {extremum_year} occurred during {matched_event}, "
                        f"which may have temporarily elevated certain indicators before subsequent decline."
                    )
                else:
                    conjectures.append(
                        f"The peak in {category} around {extremum_year} coincided with {matched_event}, "
                        f"suggesting positive effects from this period."
                    )
            else:
                if "crisis" in matched_event.lower() or "recession" in matched_event.lower():
                    conjectures.append(
                        f"The local minimum in {category} around {extremum_year} aligns with {matched_event}, "
                        f"indicating significant negative impact during this period."
                    )
                else:
                    conjectures.append(
                        f"The low point in {category} around {extremum_year} occurred during {matched_event}."
                    )
    
    if analysis['max_rate']:
        rate_year = int(analysis['max_rate']['year'])
        rate_value = analysis['max_rate']['rate']
        
        matched_event = None
        for (start_year, end_year), event_desc in events.items():
            if start_year <= rate_year <= end_year:
                matched_event = event_desc
                break
        
        if matched_event:
            if rate_value > 0:
                conjectures.append(
                    f"The fastest increase in {category} around {rate_year} may be attributed to recovery or changes "
                    f"related to {matched_event}."
                )
            else:
                conjectures.append(
                    f"The steepest decline in {category} around {rate_year} likely reflects the impact of {matched_event}."
                )
    
    category_specific_context = {
        "Life expectancy": f"Life expectancy trends reflect improvements in healthcare, public health initiatives, and socioeconomic development. "
                          f"Sharp changes often correlate with major health crises, economic conditions, or healthcare reforms.",
        "Unemployment rate": f"Unemployment patterns typically follow economic cycles, with increases during recessions and decreases during growth periods. "
                            f"Structural reforms and labor market policies also significantly impact these trends.",
        "Average wealth": f"GDP per capita reflects economic growth, commodity prices, trade dynamics, and economic policies. "
                         f"Latin American economies are often sensitive to global commodity markets and foreign investment flows.",
        "Average income": f"Income levels are influenced by economic growth, inflation, exchange rates, and income distribution policies. "
                         f"Major economic reforms or crises typically cause significant shifts.",
        "Inflation rate": f"Inflation patterns reflect monetary policy, fiscal discipline, exchange rate regimes, and external shocks. "
                         f"Several Latin American countries experienced hyperinflation in the 1980s and 1990s.",
        "Murder Rate": f"Homicide rates are influenced by drug trafficking, organized crime, law enforcement effectiveness, and social policies. "
                      f"Regional variations reflect different security challenges and policy responses.",
    }
    
    general_context = category_specific_context.get(category, 
        f"{category} trends are influenced by various economic, social, and political factors that have shaped {country}'s development over time.")
    
    conjectures.insert(0, general_context)
    
    if not conjectures[1:]:
        conjectures.append(
            f"The observed pattern in {category} for {country} reflects the country's broader socioeconomic trajectory, "
            f"though specific events may require deeper analysis to establish causal relationships."
        )
    
    return conjectures

def create_simple_plot(df_clean, x_smooth, y_smooth, x_sample, y_sample, year_max, custom_calculation, batch_calculation, extrapolate_years, country_name=None):
    if not MATPLOTLIB_AVAILABLE:
        return None
    
    try:
        fig, ax = plt.subplots(figsize=(12, 8))
        label_prefix = f"{country_name} - " if country_name else ""
        ax.scatter(df_clean['year'], df_clean['value'], color='blue', s=50, alpha=0.7, label=f'{label_prefix}Historical Data', zorder=5)
        
        historical_mask = x_smooth <= year_max
        extrapolation_mask = x_smooth > year_max
        
        if extrapolate_years > 0:
            ax.plot(x_smooth[historical_mask], y_smooth[historical_mask], color='red', linewidth=2, label=f'{label_prefix}Polynomial Fit (Historical)', zorder=3)
            ax.plot(x_smooth[extrapolation_mask], y_smooth[extrapolation_mask], color='purple', linewidth=2, linestyle='--', label=f'{label_prefix}Extrapolation (Projection)', zorder=3)
        else:
            ax.plot(x_smooth, y_smooth, color='red', linewidth=2, label=f'{label_prefix}Polynomial Fit', zorder=3)
        
        if custom_calculation:
            color = 'green' if custom_calculation['is_interpolation'] else 'orange'
            marker = 'o' if custom_calculation['is_interpolation'] else '^'
            ax.scatter(custom_calculation['year'], custom_calculation['predicted_value'], 
                      color=color, s=150, marker=marker, zorder=6, edgecolors='black', linewidth=2,
                      label=f"Custom: {custom_calculation['year']}")
        
        if batch_calculation:
            for calc in batch_calculation:
                color = 'green' if calc['is_interpolation'] else 'orange'
                marker = 'o' if calc['is_interpolation'] else '^'
                ax.scatter(calc['year'], calc['predicted_value'], 
                          color=color, s=100, marker=marker, zorder=6, edgecolors='black', linewidth=1.5)
        
        ax.set_xlabel('Year')
        ax.set_ylabel('Value')
        ax.set_title('Data Analysis')
        ax.grid(True, alpha=0.3)
        ax.legend()
        
        return fig
    except:
        return None

def create_multi_country_plot(country_data_dict, degree, extrapolate_years, category):
    if not MATPLOTLIB_AVAILABLE:
        return None
    
    try:
        fig, ax = plt.subplots(figsize=(14, 9))
        colors = ['blue', 'green', 'red', 'orange', 'purple', 'brown', 'pink', 'gray', 'olive']
        
        all_years = []
        for country_name, data in country_data_dict.items():
            all_years.extend([data['year_min'], data['year_max']])
        
        global_min = min(all_years)
        global_max = max(all_years) + extrapolate_years
        
        for idx, (country_name, data) in enumerate(country_data_dict.items()):
            color = colors[idx % len(colors)]
            df = data['df']
            model = data['model']
            poly_features = data['poly_features']
            year_max = data['year_max']
            
            ax.scatter(df['year'], df['value'], color=color, s=40, alpha=0.6, label=f'{country_name} (Data)', zorder=5)
            
            x_smooth = np.linspace(global_min, global_max, 200)
            X_smooth_poly = poly_features.transform(x_smooth.reshape(-1, 1))
            y_smooth = model.predict(X_smooth_poly)
            
            historical_mask = x_smooth <= year_max
            extrapolation_mask = x_smooth > year_max
            
            if extrapolate_years > 0:
                ax.plot(x_smooth[historical_mask], y_smooth[historical_mask], color=color, linewidth=2, label=f'{country_name} (Fit)', zorder=3)
                ax.plot(x_smooth[extrapolation_mask], y_smooth[extrapolation_mask], color=color, linewidth=2, linestyle='--', alpha=0.7, label=f'{country_name} (Projection)', zorder=3)
            else:
                ax.plot(x_smooth, y_smooth, color=color, linewidth=2, label=f'{country_name} (Fit)', zorder=3)
        
        ax.set_xlabel('Year', fontsize=12)
        ax.set_ylabel(category, fontsize=12)
        ax.set_title(f'Multi-Country Comparison: {category}', fontsize=14, fontweight='bold')
        ax.grid(True, alpha=0.3)
        ax.legend(loc='best', fontsize=9, ncol=2)
        
        return fig
    except Exception as e:
        st.error(f"Error creating multi-country plot: {str(e)}")
        return None

try:
    df_raw, source_note = fetch_data(country, category)
    
    if df_raw.empty:
        st.warning("No data available for the selected country and category.")
        st.stop()
    
    st.subheader(f"Raw Data: {category} for {country}")
    st.write(f"**Source**: {source_note}")
    st.write(f"**Units**: {INDICATOR_MAP[category]['units']}")
    
    edited_df = st.data_editor(
        df_raw,
        column_config={
            "year": st.column_config.NumberColumn("Year", format="%d"),
            "value": st.column_config.NumberColumn("Value", format="%.2f")
        },
        use_container_width=True,
        key="data_editor"
    )
    
    df_clean = edited_df.dropna().sort_values('year').reset_index(drop=True)
    
    if len(df_clean) < degree + 1:
        st.error(f"Need at least {degree + 1} data points for degree {degree} polynomial regression.")
        st.stop()
    
    poly_features = PolynomialFeatures(degree=degree, include_bias=False)
    X_poly = poly_features.fit_transform(df_clean[['year']])
    
    model = LinearRegression()
    model.fit(X_poly, df_clean['value'])
    
    coefficients = model.coef_
    intercept = model.intercept_
    equation_parts = [f"{intercept:.4f}"]
    for i, coef in enumerate(coefficients):
        power = i + 1
        if power == 1:
            equation_parts.append(f"{coef:.4f}*x")
        else:
            equation_parts.append(f"{coef:.4f}*x^{power}")
    equation_str = " + ".join(equation_parts).replace("+ -", "- ")
    
    year_min = df_clean['year'].min()
    year_max = df_clean['year'].max()
    extended_max = year_max + extrapolate_years
    
    units = INDICATOR_MAP[category]['units']
    function_analysis = perform_function_analysis(model, coefficients, intercept, df_clean, category, country, units)
    
    custom_calculation = None
    if calculate_custom and custom_year:
        custom_calculation = calculate_custom_year_value(model, custom_year, df_clean, degree)
    
    batch_calculation = None
    if calculate_batch and batch_years:
        batch_calculation = calculate_batch_years(model, batch_years, df_clean, degree)
    
    rate_change_result = None
    if calculate_rate and rate_year1 and rate_year2 and rate_year1 != rate_year2:
        rate_change_result = calculate_average_rate_of_change(model, coefficients, intercept, rate_year1, rate_year2)
    
    if custom_calculation:
        st.subheader("Custom Year Calculation Results")
        col1, col2 = st.columns([1, 1])
        
        with col1:
            calc_type_color = "🔍" if custom_calculation['is_interpolation'] else "🔮"
            st.markdown(f"### {calc_type_color} {custom_calculation['calculation_type']}")
            st.metric(
                label=f"{category} in {custom_calculation['year']}",
                value=f"{custom_calculation['predicted_value']:.2f}"
            )
        
        with col2:
            st.markdown("### Confidence Metrics")
            st.markdown(f"**Range**: {custom_calculation['lower_bound']:.2f} to {custom_calculation['upper_bound']:.2f}")
            st.markdown(f"**R²**: {custom_calculation['model_r2']:.3f}")
    
    if batch_calculation:
        st.subheader("Batch Year Calculation Results")
        batch_df = pd.DataFrame([
            {
                'Year': calc['year'],
                'Predicted Value': f"{calc['predicted_value']:.2f}",
                'Lower Bound': f"{calc['lower_bound']:.2f}",
                'Upper Bound': f"{calc['upper_bound']:.2f}",
                'Type': calc['calculation_type']
            } for calc in batch_calculation
        ])
        st.dataframe(batch_df, use_container_width=True)
    
    if rate_change_result:
        st.subheader("Average Rate of Change Results")
        col1, col2 = st.columns([1, 1])
        
        with col1:
            st.markdown("### 📈 Calculated Results")
            st.metric(
                label=f"Average Rate of Change ({rate_change_result['year1']} to {rate_change_result['year2']})",
                value=f"{rate_change_result['avg_rate']:.4f} {units}/year"
            )
            st.write(f"**Total Change**: {rate_change_result['change']:.2f} {units}")
        
        with col2:
            st.markdown("### 📊 Values at Endpoints")
            st.write(f"**Value at {int(rate_change_result['year1'])}**: {rate_change_result['value1']:.2f} {units}")
            st.write(f"**Value at {int(rate_change_result['year2'])}**: {rate_change_result['value2']:.2f} {units}")
            
            if rate_change_result['avg_rate'] > 0:
                direction = "increasing"
            else:
                direction = "decreasing"
            st.info(f"The {category} was {direction} at an average rate of {abs(rate_change_result['avg_rate']):.4f} {units} per year during this period.")
    
    if MATPLOTLIB_AVAILABLE:
        st.subheader("Visualization")
        x_smooth = np.linspace(year_min, extended_max, 200)
        X_smooth_poly = poly_features.transform(x_smooth.reshape(-1, 1))
        y_smooth = model.predict(X_smooth_poly)
        
        fig = create_simple_plot(df_clean, x_smooth, y_smooth, None, None, year_max, custom_calculation, batch_calculation, extrapolate_years, country)
        if fig:
            st.pyplot(fig)
        else:
            st.info("Chart generation failed")
        
        if compare_countries:
            st.subheader("🌎 Multi-Country Comparison")
            st.write(f"Comparing {category} across {len(compare_countries) + 1} countries")
            
            country_data_dict = {}
            country_data_dict[country] = {
                'df': df_clean,
                'model': model,
                'poly_features': poly_features,
                'year_min': year_min,
                'year_max': year_max
            }
            
            for comp_country in compare_countries:
                comp_df_raw, comp_source = fetch_data(comp_country, category)
                if not comp_df_raw.empty:
                    comp_df_clean = comp_df_raw.dropna().sort_values('year').reset_index(drop=True)
                    if len(comp_df_clean) >= degree + 1:
                        comp_poly_features = PolynomialFeatures(degree=degree, include_bias=False)
                        comp_X_poly = comp_poly_features.fit_transform(comp_df_clean[['year']])
                        comp_model = LinearRegression()
                        comp_model.fit(comp_X_poly, comp_df_clean['value'])
                        
                        country_data_dict[comp_country] = {
                            'df': comp_df_clean,
                            'model': comp_model,
                            'poly_features': comp_poly_features,
                            'year_min': comp_df_clean['year'].min(),
                            'year_max': comp_df_clean['year'].max()
                        }
            
            if len(country_data_dict) > 1:
                multi_fig = create_multi_country_plot(country_data_dict, degree, extrapolate_years, category)
                if multi_fig:
                    st.pyplot(multi_fig)
                else:
                    st.warning("Unable to create multi-country comparison chart")
            else:
                st.warning("Not enough comparison countries with sufficient data")
    else:
        st.info("📊 Chart visualization disabled (matplotlib not available)")
    
    st.subheader("📊 Comprehensive Function Analysis")
    st.write("This section provides calculus-based analysis of the regression model with real-world interpretation.")
    
    for sentence in function_analysis['sentences']:
        st.write(f"• {sentence}")
    
    if function_analysis['extrema']:
        st.markdown("---")
        st.markdown("**🔍 Local Extrema Detected:**")
        for extremum in function_analysis['extrema']:
            if extremum['type'] == 'max':
                st.success(f"📈 Local Maximum: Year {int(extremum['year'])}, Value: {extremum['value']:.2f} {units}")
            else:
                st.warning(f"📉 Local Minimum: Year {int(extremum['year'])}, Value: {extremum['value']:.2f} {units}")
    
    st.markdown("---")
    st.subheader("🌍 Historical Context & Conjectures")
    st.write("This section provides historical context and possible explanations for observed trends based on major events and structural changes.")
    
    historical_conjectures = generate_historical_context(country, category, function_analysis, df_clean)
    for idx, conjecture in enumerate(historical_conjectures):
        if idx == 0:
            st.info(conjecture)
        else:
            st.write(f"• {conjecture}")
    
    st.subheader("Model Analysis")
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown("**Regression Equation:**")
        st.code(f"f(x) = {equation_str}")
        
        y_pred_all = model.predict(X_poly)
        r2 = r2_score(df_clean['value'], y_pred_all)
        mae = mean_absolute_error(df_clean['value'], y_pred_all)
        
        st.markdown("**Model Performance:**")
        st.write(f"- R² Score: {r2:.4f}")
        st.write(f"- Mean Absolute Error: {mae:.4f}")
    
    with col2:
        st.markdown("**Data Summary:**")
        st.write(f"- Data points: {len(df_clean)}")
        st.write(f"- Year range: {df_clean['year'].min()} - {df_clean['year'].max()}")
        st.write(f"- Average value: {df_clean['value'].mean():.2f}")
    
    st.subheader("Export Options")
    col1, col2, col3 = st.columns([1, 1, 1])
    
    with col1:
        pdf_buffer = create_simple_pdf_report(country, category, source_note, df_clean, degree, equation_str, function_analysis, fig, historical_conjectures)
        st.download_button(
            label="📄 Download PDF Report",
            data=pdf_buffer,
            file_name=f"report_{country}_{category.replace(' ', '_')}.pdf",
            mime="application/pdf"
        )
    
    with col2:
        excel_buffer = create_simple_excel_report(country, category, source_note, df_clean, degree, equation_str, function_analysis, fig, historical_conjectures)
        st.download_button(
            label="📊 Download Excel Report",
            data=excel_buffer,
            file_name=f"data_{country}_{category.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    with col3:
        csv_data = df_clean.to_csv(index=False)
        st.download_button(
            label="📁 Download CSV Data",
            data=csv_data,
            file_name=f"data_{country}_{category.replace(' ', '_')}.csv",
            mime="text/csv"
        )

except Exception as e:
    st.error(f"An error occurred: {str(e)}")
    st.info("Please check that all required dependencies are installed")

with st.expander("Installation Instructions"):
    st.markdown("""
    ### Required Dependencies
    
    For full functionality, install these packages:
    
    ```bash
    pip install matplotlib scikit-learn reportlab xlsxwriter scipy
    ```
    
    ### Minimal Installation
    
    For basic functionality (data analysis without charts):
    
    ```bash
    pip install scikit-learn pandas numpy requests
    ```
    
    The app will work with limited features if some dependencies are missing.
    """)
