#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Dashboard - Streamlit
=====================
"""

import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import pandas as pd
from datetime import datetime
from database import BillingDatabase

# Page config
st.set_page_config(
    page_title="דשבורד ניהולי",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for RTL and styling
st.markdown("""
<style>
    /* RTL Support */
    .stApp {
        direction: rtl;
    }

    /* Main header */
    .main-header {
        background: linear-gradient(135deg, #2c3e50 0%, #3498db 100%);
        padding: 20px;
        border-radius: 10px;
        margin-bottom: 20px;
        text-align: center;
    }

    .main-header h1 {
        color: white;
        margin: 0;
        font-size: 2.5em;
    }

    /* Metric cards */
    .metric-card {
        background: white;
        padding: 20px;
        border-radius: 10px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        text-align: center;
        border-right: 4px solid #3498db;
    }

    .metric-value {
        font-size: 2em;
        font-weight: bold;
        color: #2c3e50;
    }

    .metric-label {
        color: #7f8c8d;
        font-size: 1em;
    }

    /* Section headers */
    .section-header {
        background: #2c3e50;
        color: white;
        padding: 10px 20px;
        border-radius: 5px;
        margin: 20px 0 10px 0;
    }

    /* Hide Streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    /* Tab styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }

    .stTabs [data-baseweb="tab"] {
        background-color: #f0f0f0;
        border-radius: 5px;
        padding: 10px 20px;
    }

    .stTabs [aria-selected="true"] {
        background-color: #3498db;
        color: white;
    }
</style>
""", unsafe_allow_html=True)

# Initialize database
@st.cache_resource
def get_database():
    return BillingDatabase()

db = get_database()

# Header
st.markdown("""
<div class="main-header">
    <h1>📊 דשבורד ניהולי</h1>
</div>
""", unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.markdown("### 🔄 רענון נתונים")
    if st.button("רענן דשבורד", type="primary", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

    st.markdown("---")
    st.markdown("### 📅 תאריך")
    st.info(f"📆 {datetime.now().strftime('%d/%m/%Y')}")
    st.info(f"🕐 {datetime.now().strftime('%H:%M')}")

# Main tabs
tab1, tab2, tab3 = st.tabs(["💰 חיובים", "📋 ביקורת ומס", "⏱️ שעות עבודה"])

# ============ TAB 1: BILLING ============
with tab1:
    # Get data
    billing_summary = db.get_billing_summary()
    month_summary = db.get_current_month_billing_summary()

    # Top metrics row
    st.markdown("### 📈 סיכום מצטבר")
    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            label="סה״כ חיובים",
            value=f"₪{billing_summary['total']:,.0f}",
            delta=None
        )

    with col2:
        st.metric(
            label="חיובי לקוחות",
            value=f"₪{billing_summary['clients_total']:,.0f}",
            delta=f"{(billing_summary['clients_total']/billing_summary['total']*100) if billing_summary['total'] > 0 else 0:.1f}%"
        )

    with col3:
        st.metric(
            label="חיובי חברים",
            value=f"₪{billing_summary['friends_total']:,.0f}",
            delta=f"{(billing_summary['friends_total']/billing_summary['total']*100) if billing_summary['total'] > 0 else 0:.1f}%"
        )

    st.markdown("---")

    # Charts row
    col1, col2 = st.columns(2)

    with col1:
        # Pie chart - cumulative
        if billing_summary['total'] > 0:
            fig_pie = px.pie(
                values=[billing_summary['clients_total'], billing_summary['friends_total']],
                names=['לקוחות', 'חברים'],
                title='חלוקת חיובים מצטברים',
                color_discrete_sequence=['#3498db', '#9b59b6'],
                hole=0.4
            )
            fig_pie.update_traces(textposition='inside', textinfo='percent+label+value',
                                  texttemplate='%{label}<br>₪%{value:,.0f}<br>(%{percent})')
            fig_pie.update_layout(
                font=dict(family="Segoe UI", size=12),
                legend=dict(orientation="h", yanchor="bottom", y=-0.2)
            )
            st.plotly_chart(fig_pie, use_container_width=True)
        else:
            st.info("אין נתוני חיובים")

    with col2:
        # Bar chart - top 10 clients
        clients_data = db.get_billing_by_client(friends_only=False)[:10]
        if clients_data:
            df_clients = pd.DataFrame(clients_data)
            fig_bar = px.bar(
                df_clients,
                x='total',
                y='client_name',
                orientation='h',
                title='Top 10 לקוחות - חיובים מצטברים',
                color='total',
                color_continuous_scale='Blues'
            )
            fig_bar.update_layout(
                yaxis={'categoryorder': 'total ascending'},
                xaxis_title='סכום (₪)',
                yaxis_title='',
                showlegend=False,
                font=dict(family="Segoe UI", size=11)
            )
            fig_bar.update_traces(texttemplate='₪%{x:,.0f}', textposition='outside')
            st.plotly_chart(fig_bar, use_container_width=True)
        else:
            st.info("אין נתוני לקוחות")

    st.markdown("---")
    st.markdown("### 📅 חודש נוכחי")

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            label=f"סה״כ חודש {month_summary.get('month', '')}",
            value=f"₪{month_summary['total']:,.0f}"
        )

    with col2:
        st.metric(
            label="לקוחות - חודש נוכחי",
            value=f"₪{month_summary['clients_total']:,.0f}"
        )

    with col3:
        st.metric(
            label="חברים - חודש נוכחי",
            value=f"₪{month_summary['friends_total']:,.0f}"
        )

    col1, col2 = st.columns(2)

    with col1:
        # Current month pie
        if month_summary['total'] > 0:
            fig_month_pie = px.pie(
                values=[month_summary['clients_total'], month_summary['friends_total']],
                names=['לקוחות', 'חברים'],
                title=f'חלוקת חיובים - חודש {month_summary.get("month", "")}',
                color_discrete_sequence=['#27ae60', '#f39c12'],
                hole=0.4
            )
            fig_month_pie.update_traces(textposition='inside', textinfo='percent+label+value',
                                        texttemplate='%{label}<br>₪%{value:,.0f}<br>(%{percent})')
            st.plotly_chart(fig_month_pie, use_container_width=True)
        else:
            st.info("אין נתונים לחודש הנוכחי")

    with col2:
        # Current month top clients
        month_clients = db.get_current_month_billing_by_client(friends_only=False)[:10]
        if month_clients:
            df_month = pd.DataFrame(month_clients)
            fig_month_bar = px.bar(
                df_month,
                x='total',
                y='client_name',
                orientation='h',
                title='Top 10 לקוחות - חודש נוכחי',
                color='total',
                color_continuous_scale='Greens'
            )
            fig_month_bar.update_layout(
                yaxis={'categoryorder': 'total ascending'},
                xaxis_title='סכום (₪)',
                yaxis_title='',
                showlegend=False
            )
            fig_month_bar.update_traces(texttemplate='₪%{x:,.0f}', textposition='outside')
            st.plotly_chart(fig_month_bar, use_container_width=True)
        else:
            st.info("אין נתונים לחודש הנוכחי")

# ============ TAB 2: AUDIT & TAX ============
with tab2:
    audit_counts = db.get_audit_status_counts()
    tax_counts = db.get_tax_status_counts()

    st.markdown("### 📋 מעקב ביקורת")

    col1, col2, col3 = st.columns(3)

    with col1:
        # Material received
        fig1 = go.Figure(data=[go.Pie(
            labels=['התקבל חומר', 'לא התקבל'],
            values=[audit_counts['material_received'], audit_counts['material_not_received']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig1.update_layout(
            title='התחלת ביקורת',
            annotations=[dict(text=f"{audit_counts['total']}", x=0.5, y=0.5, font_size=20, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.3)
        )
        st.plotly_chart(fig1, use_container_width=True)

    with col2:
        # Draft sent
        fig2 = go.Figure(data=[go.Pie(
            labels=['נשלחה טיוטא', 'לא נשלחה'],
            values=[audit_counts['draft_sent'], audit_counts['draft_not_sent']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig2.update_layout(
            title='שליחת טיוטא',
            annotations=[dict(text=f"{audit_counts['total']}", x=0.5, y=0.5, font_size=20, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.3)
        )
        st.plotly_chart(fig2, use_container_width=True)

    with col3:
        # Report signed
        fig3 = go.Figure(data=[go.Pie(
            labels=['דוח חתום', 'לא חתום'],
            values=[audit_counts['report_signed'], audit_counts['report_not_signed']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig3.update_layout(
            title='דוח כספי חתום',
            annotations=[dict(text=f"{audit_counts['total']}", x=0.5, y=0.5, font_size=20, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.3)
        )
        st.plotly_chart(fig3, use_container_width=True)

    st.markdown("---")
    st.markdown("### 📝 מעקב מס")

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        fig_tax1 = go.Figure(data=[go.Pie(
            labels=['התקבל', 'לא התקבל'],
            values=[tax_counts['received_from_employee_yes'], tax_counts['received_from_employee_no']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig_tax1.update_layout(
            title='התקבל מעובד',
            annotations=[dict(text=f"{tax_counts['total']}", x=0.5, y=0.5, font_size=16, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.4),
            height=300
        )
        st.plotly_chart(fig_tax1, use_container_width=True)

    with col2:
        fig_tax2 = go.Figure(data=[go.Pie(
            labels=['עבר', 'לא עבר'],
            values=[tax_counts['keren_yes'], tax_counts['keren_no']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig_tax2.update_layout(
            title='עבר לקרן',
            annotations=[dict(text=f"{tax_counts['total']}", x=0.5, y=0.5, font_size=16, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.4),
            height=300
        )
        st.plotly_chart(fig_tax2, use_container_width=True)

    with col3:
        fig_tax3 = go.Figure(data=[go.Pie(
            labels=['נשלח', 'לא נשלח'],
            values=[tax_counts['sent_for_signature_yes'], tax_counts['sent_for_signature_no']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig_tax3.update_layout(
            title='נשלח לחתימת לקוח',
            annotations=[dict(text=f"{tax_counts['total']}", x=0.5, y=0.5, font_size=16, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.4),
            height=300
        )
        st.plotly_chart(fig_tax3, use_container_width=True)

    with col4:
        fig_tax4 = go.Figure(data=[go.Pie(
            labels=['נשלח', 'לא נשלח'],
            values=[tax_counts['sent_to_sigal_yes'], tax_counts['sent_to_sigal_no']],
            hole=0.5,
            marker_colors=['#27ae60', '#e74c3c']
        )])
        fig_tax4.update_layout(
            title='נשלח לסיגל',
            annotations=[dict(text=f"{tax_counts['total']}", x=0.5, y=0.5, font_size=16, showarrow=False)],
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.4),
            height=300
        )
        st.plotly_chart(fig_tax4, use_container_width=True)

    # Summary bar chart
    st.markdown("---")
    st.markdown("### 📊 סיכום מצב")

    # Create summary data
    summary_data = {
        'קטגוריה': ['התחלת ביקורת', 'שליחת טיוטא', 'דוח חתום', 'התקבל מעובד', 'עבר לקרן', 'נשלח לחתימה', 'נשלח לסיגל'],
        'הושלם': [audit_counts['material_received'], audit_counts['draft_sent'], audit_counts['report_signed'],
                  tax_counts['received_from_employee_yes'], tax_counts['keren_yes'],
                  tax_counts['sent_for_signature_yes'], tax_counts['sent_to_sigal_yes']],
        'לא הושלם': [audit_counts['material_not_received'], audit_counts['draft_not_sent'], audit_counts['report_not_signed'],
                     tax_counts['received_from_employee_no'], tax_counts['keren_no'],
                     tax_counts['sent_for_signature_no'], tax_counts['sent_to_sigal_no']]
    }
    df_summary = pd.DataFrame(summary_data)

    fig_summary = go.Figure(data=[
        go.Bar(name='הושלם', x=df_summary['קטגוריה'], y=df_summary['הושלם'], marker_color='#27ae60'),
        go.Bar(name='לא הושלם', x=df_summary['קטגוריה'], y=df_summary['לא הושלם'], marker_color='#e74c3c')
    ])
    fig_summary.update_layout(
        barmode='stack',
        title='סיכום מצב כללי - ביקורת ומס',
        xaxis_title='',
        yaxis_title='מספר לקוחות',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_summary, use_container_width=True)

# ============ TAB 3: WORK HOURS ============
with tab3:
    hours_data = db.get_work_hours_summary_by_client()

    # Convert to decimal hours
    for item in hours_data:
        total_mins = item['total_hours'] * 60 + item['total_minutes']
        item['decimal_hours'] = round(total_mins / 60, 2)

    hours_data.sort(key=lambda x: x['decimal_hours'], reverse=True)

    total_hours = sum(d['decimal_hours'] for d in hours_data)
    total_clients = len(hours_data)

    st.markdown("### ⏱️ סיכום שעות עבודה")

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(label="סה״כ שעות", value=f"{total_hours:,.1f}")

    with col2:
        st.metric(label="מספר לקוחות", value=f"{total_clients}")

    with col3:
        avg_hours = total_hours / total_clients if total_clients > 0 else 0
        st.metric(label="ממוצע שעות ללקוח", value=f"{avg_hours:.1f}")

    st.markdown("---")

    if hours_data:
        col1, col2 = st.columns([2, 1])

        with col1:
            # Bar chart
            df_hours = pd.DataFrame(hours_data[:15])
            fig_hours = px.bar(
                df_hours,
                x='decimal_hours',
                y='client_name',
                orientation='h',
                title='Top 15 לקוחות לפי שעות עבודה',
                color='decimal_hours',
                color_continuous_scale='Blues'
            )
            fig_hours.update_layout(
                yaxis={'categoryorder': 'total ascending'},
                xaxis_title='שעות',
                yaxis_title='',
                showlegend=False,
                height=500
            )
            fig_hours.update_traces(texttemplate='%{x:.1f}', textposition='outside')
            st.plotly_chart(fig_hours, use_container_width=True)

        with col2:
            # Pie chart of top 10
            top_10 = hours_data[:10]
            others_hours = sum(d['decimal_hours'] for d in hours_data[10:])

            pie_data = {
                'client': [d['client_name'][:15] for d in top_10] + (['אחרים'] if others_hours > 0 else []),
                'hours': [d['decimal_hours'] for d in top_10] + ([others_hours] if others_hours > 0 else [])
            }

            fig_pie_hours = px.pie(
                values=pie_data['hours'],
                names=pie_data['client'],
                title='התפלגות שעות - Top 10',
                hole=0.3
            )
            fig_pie_hours.update_traces(textposition='inside', textinfo='percent')
            fig_pie_hours.update_layout(height=500)
            st.plotly_chart(fig_pie_hours, use_container_width=True)

        # Data table
        st.markdown("---")
        st.markdown("### 📋 טבלת סיכום מלאה")

        df_table = pd.DataFrame(hours_data)
        df_table = df_table.rename(columns={
            'client_name': 'שם לקוח',
            'client_number': 'מספר לקוח',
            'total_hours': 'שעות',
            'total_minutes': 'דקות',
            'decimal_hours': 'סה"כ שעות',
            'record_count': 'רשומות'
        })

        st.dataframe(
            df_table,
            use_container_width=True,
            hide_index=True,
            column_config={
                "סה\"כ שעות": st.column_config.NumberColumn(format="%.2f"),
            }
        )
    else:
        st.info("אין נתוני שעות עבודה")

# Footer
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #7f8c8d; padding: 10px;">
    📊 דשבורד ניהולי | עודכן: """ + datetime.now().strftime('%d/%m/%Y %H:%M') + """
</div>
""", unsafe_allow_html=True)
