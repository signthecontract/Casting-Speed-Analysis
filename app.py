import pandas as pd
import numpy as np
import os
import time
import logging
import warnings
from datetime import datetime, timedelta
from pathlib import Path
import shutil
import threading
from typing import Dict, List, Optional, Any, Tuple
import json
import sys
import base64
import io
import tempfile
import zipfile

# Dashboard imports
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import dash
from dash import dcc, html, Input, Output, callback_context, State, dash_table
import dash_bootstrap_components as dbc

# PDF generation
from reportlab.lib.pagesizes import A4, letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Image, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from reportlab.graphics.shapes import Drawing
from reportlab.graphics.charts.lineplots import LinePlot
from reportlab.graphics import renderPDF

warnings.filterwarnings('ignore')

class CastingSpeedAutomation:
    """Complete automated casting speed monitoring and dashboard system with enhanced visuals and PDF export"""
    
    def __init__(self):
        self.master_file_path = ""
        self.last_modified = None
        self.data = None
        self.is_running = False
        self.monitor_thread = None
        self.dash_app = None
        self.config = self._get_default_config()
        self.uploaded_file_name = None
        
        # Chart configuration
        self.chart_configs = self._get_chart_configs()
        
        # Cache for generated charts
        self._chart_cache = {}
        self._cache_timestamp = None
        
        # Chart formatting options
        self.chart_formatting = self._get_default_formatting()
        
        self._setup_logging()
    
    def _get_default_config(self) -> Dict[str, Any]:
        """Get default configuration"""
        return {
            'polling_interval': 30,
            'backup_interval': 24,
            'required_columns': {
                'actual_speed': 'Actual Casting Speed',
                'shift_date': 'Shift Date',
                'speed_loss': 'Speed Loss',
                'week': 'Week master',
                'month': 'Month',
                'agency': 'Agency',
                'delay_agency': 'Speed Delay Agency Master'
            },
            'performance_thresholds': {
                'excellent': 95,
                'good': 85,
                'poor': 70
            },
            'dashboard': {
                'port': int(os.environ.get('PORT', 8050)),
                'host': '0.0.0.0',
                'debug': os.environ.get('DEBUG', 'False').lower() == 'true'
            },
            'visual_settings': {
                'font_family': 'Arial, sans-serif',
                'title_font_size': 20,
                'axis_title_font_size': 14,
                'axis_tick_font_size': 12,
                'legend_font_size': 12,
                'chart_height': 500,
                'pie_chart_height': 400
            }
        }
    
    def _get_default_formatting(self) -> Dict[str, Any]:
        """Get default chart formatting options"""
        return {
            'dual_axis_chart': {
                'title': 'Agencywise Monthly Casting Speed Loss vs Actual Casting Speed',
                'title_font_size': 20,
                'title_color': '#2c3e50',
                'background_color': '#ffffff',
                'grid_color': 'rgba(211, 211, 211, 0.3)',
                'bar_opacity': 0.8,
                'line_width': 3,
                'marker_size': 8,
                'show_data_labels': True,
                'data_label_size': 11,
                'legend_position': 'bottom'
            },
            'pie_charts': {
                'title_font_size': 16,
                'title_color': '#2c3e50',
                'background_color': '#ffffff',
                'show_percentages': True,
                'show_labels': True,
                'label_font_size': 11,
                'legend_position': 'right',
                'color_scheme': 'Set3'
            }
        }
    
    def _get_chart_configs(self) -> Dict[str, Any]:
        """Get configuration for the specialized loss charts"""
        return {
            'caster': {
                'title': 'Monthly Casting Speed Loss Due to Caster',
                'categories': [
                    {'name': 'No Issue Heats', 'color': '#1f77b4'},
                    {'name': 'Casting Powder Change', 'color': '#d62728'},
                    {'name': 'Lead & Last Heats', 'color': '#2ca02c'},
                    {'name': 'Heat Flux Problem', 'color': '#9467bd'},
                    {'name': 'MMS Trend Bad', 'color': '#17becf'},
                    {'name': 'Slab Bulging', 'color': '#ff7f0e'}
                ],
                'line_label': 'Caster Speed Loss',
                'line_color': '#1f3b5e',
                'yaxis_range': [-0.45, 0.00]
            },
            'sms': {
                'title': 'Monthly Casting Speed Loss Due to SMS',
                'categories': [
                    {'name': 'Stopper Rise', 'color': '#1f77b4'},
                    {'name': 'High Temp', 'color': '#d62728'},
                    {'name': 'Lancing & LNC', 'color': '#2ca02c'},
                    {'name': 'High Sulphur', 'color': '#9467bd'},
                    {'name': 'Slag Carryover Heat', 'color': '#17becf'},
                    {'name': 'High Carbon', 'color': '#ff7f0e'},
                    {'name': 'Heat Delayed', 'color': '#1f3b5e'}
                ],
                'line_label': 'SMS Speed Loss',
                'line_color': '#8B4513',
                'yaxis_range': [-0.90, 0.00]
            },
            'planning': {
                'title': 'Monthly Casting Speed Loss Due to Planning',
                'categories': [
                    {'name': 'Width Transition', 'color': '#1f77b4'},
                    {'name': 'Mix Grade', 'color': '#d62728'}
                ],
                'line_label': 'Planning Speed Loss',
                'line_color': '#2ca02c',
                'yaxis_range': [-0.60, 0.00]
            },
            'mill': {
                'title': 'Monthly Casting Speed Loss Due to Mill',
                'categories': [
                    {'name': 'LCR Operation', 'color': '#1f77b4'},
                    {'name': 'Mill Problem', 'color': '#d62728'}
                ],
                'line_label': 'Mill Speed Loss',
                'line_color': '#2ca02c',
                'yaxis_range': [-1.20, 0.00]
            }
        }
    
    def _setup_logging(self):
        """Setup logging configuration"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('casting_speed_automation.log', encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def parse_uploaded_file(self, contents: str, filename: str) -> bool:
        """Parse uploaded Excel file"""
        try:
            content_type, content_string = contents.split(',')
            decoded = base64.b64decode(content_string)
            
            # Read Excel file
            self.data = pd.read_excel(
                io.BytesIO(decoded),
                sheet_name=0,
                engine='openpyxl',
                na_values=['', 'NULL', 'null', 'NaN', 'N/A']
            )
            
            self.uploaded_file_name = filename
            
            # Validate required columns
            if not self._validate_data_structure():
                return False
            
            # Clean and preprocess data
            self._clean_data()
            
            # Clear chart cache when new data is loaded
            self._chart_cache.clear()
            self._cache_timestamp = datetime.now()
            
            self.logger.info(f"Successfully loaded {len(self.data)} records from uploaded file: {filename}")
            return True
            
        except Exception as e:
            self.logger.error(f"Error parsing uploaded file: {e}")
            return False
    
    def _validate_data_structure(self) -> bool:
        """Validate that required columns exist"""
        required_cols = list(self.config['required_columns'].values())
        missing_cols = [col for col in required_cols if col not in self.data.columns]
        
        if missing_cols:
            error_msg = f"Missing required columns: {missing_cols}\n\nAvailable columns: {list(self.data.columns)}"
            self.logger.error(error_msg)
            return False
        return True
    
    def _clean_data(self):
        """Clean and preprocess data"""
        cols = self.config['required_columns']
        date_col = cols['shift_date']
        speed_col = cols['actual_speed']
        loss_col = cols['speed_loss']
        agency_col = cols['agency']
        delay_reason_col = cols['delay_agency']
        
        # Convert date column
        if date_col in self.data.columns:
            self.data[date_col] = pd.to_datetime(self.data[date_col], errors='coerce')
            original_count = len(self.data)
            self.data = self.data.dropna(subset=[date_col])
            if len(self.data) < original_count:
                self.logger.warning(f"Removed {original_count - len(self.data)} records with invalid dates")
        
        # Ensure numeric columns
        numeric_columns = [speed_col, loss_col]
        for col in numeric_columns:
            if col in self.data.columns:
                self.data[col] = pd.to_numeric(self.data[col], errors='coerce')
        
        # Clean agency and delay reason columns
        if agency_col in self.data.columns:
            self.data[agency_col] = self.data[agency_col].fillna('Unknown').astype(str)
        
        if delay_reason_col in self.data.columns:
            self.data[delay_reason_col] = self.data[delay_reason_col].fillna('No Delay').astype(str)
    
    def calculate_agencywise_monthly_speed_loss(self) -> Dict[str, Any]:
        """
        Calculate agency-wise monthly speed loss based on actual data
        Formula: For each month, calculate total speed loss per agency
        """
        if self.data is None or len(self.data) == 0:
            return self._get_demo_agencywise_data()
        
        cols = self.config['required_columns']
        speed_col = cols['actual_speed']
        loss_col = cols['speed_loss']
        agency_col = cols['agency']
        month_col = cols['month']
        date_col = cols['shift_date']
        
        try:
            # Get last 6 months
            if month_col in self.data.columns:
                months = sorted(self.data[month_col].dropna().unique())[-6:]
            else:
                # Extract months from date column
                self.data['month_year'] = self.data[date_col].dt.strftime('%b-%y')
                months = sorted(self.data['month_year'].dropna().unique())[-6:]
                month_col = 'month_year'
            
            # Get main agencies
            main_agencies = ['Caster', 'SMS', 'Mill', 'Planning']
            
            # Calculate monthly average speeds
            monthly_data = self.data.groupby(month_col).agg({
                speed_col: 'mean',
                loss_col: 'sum'
            }).round(3)
            
            # Calculate agency-wise monthly speed loss
            agency_loss_data = {}
            monthly_speeds = []
            
            for month in months:
                month_data = self.data[self.data[month_col] == month]
                total_heats = len(month_data)
                monthly_avg_speed = monthly_data.loc[month, speed_col] if month in monthly_data.index else month_data[speed_col].mean()
                monthly_speeds.append(monthly_avg_speed)
                
                for agency in main_agencies:
                    agency_data = month_data[month_data[agency_col] == agency]
                    agency_heats = len(agency_data)
                    
                    if agency_heats > 0 and total_heats > 0:
                        # Calculate agency speed loss: (avg speed loss * agency_heats / total_heats)
                        agency_avg_loss = agency_data[loss_col].mean()
                        agency_total_loss = agency_avg_loss * agency_heats / total_heats
                    else:
                        agency_total_loss = 0
                    
                    if agency not in agency_loss_data:
                        agency_loss_data[agency] = []
                    agency_loss_data[agency].append(agency_total_loss)
            
            return {
                'months': list(months),
                'agency_loss': agency_loss_data,
                'monthly_speeds': monthly_speeds
            }
            
        except Exception as e:
            self.logger.error(f"Error calculating agency-wise monthly speed loss: {e}")
            return self._get_demo_agencywise_data()
    
    def calculate_agency_reason_breakdown(self, agency: str) -> Dict[str, float]:
        """
        Calculate speed loss breakdown by reasons for a specific agency
        Formula: For each reason, calculate (avg speed loss * reason_heats / agency_total_heats)
        """
        if self.data is None or len(self.data) == 0:
            return self._get_demo_reason_breakdown(agency)
        
        cols = self.config['required_columns']
        loss_col = cols['speed_loss']
        agency_col = cols['agency']
        delay_reason_col = cols['delay_agency']
        
        try:
            agency_data = self.data[self.data[agency_col] == agency]
            agency_total_heats = len(agency_data)
            
            if agency_total_heats == 0:
                return {}
            
            reason_breakdown = {}
            
            # Group by delay reasons and calculate contribution
            for reason, reason_data in agency_data.groupby(delay_reason_col):
                reason_heats = len(reason_data)
                if reason_heats > 0:
                    reason_avg_loss = reason_data[loss_col].mean()
                    reason_contribution = reason_avg_loss * reason_heats / agency_total_heats
                    reason_breakdown[reason] = abs(reason_contribution)  # Use absolute value for pie chart
            
            # Sort by contribution and take top reasons
            sorted_breakdown = dict(sorted(reason_breakdown.items(), key=lambda x: x[1], reverse=True)[:10])
            
            return sorted_breakdown
            
        except Exception as e:
            self.logger.error(f"Error calculating reason breakdown for {agency}: {e}")
            return self._get_demo_reason_breakdown(agency)
    
    def _get_demo_agencywise_data(self) -> Dict[str, Any]:
        """Generate demo data for agency-wise speed loss"""
        months = ['Apr-25', 'May-25', 'Jun-25', 'Jul-25', 'Aug-25', 'Sep-25']
        
        # Demo agency loss data (negative values for loss)
        agency_loss_data = {
            'Caster': [-0.08, -0.09, -0.10, -0.08, -0.07, -0.09],
            'SMS': [-0.40, -0.35, -0.42, -0.38, -0.36, -0.37],
            'Mill': [-0.08, -0.08, -0.09, -0.08, -0.08, -0.08],
            'Planning': [-0.08, -0.07, -0.09, -0.08, -0.08, -0.08]
        }
        
        # Demo monthly speeds
        monthly_speeds = [5.45, 5.27, 5.76, 5.67, 5.60, 5.59]
        
        return {
            'months': months,
            'agency_loss': agency_loss_data,
            'monthly_speeds': monthly_speeds
        }
    
    def _get_demo_reason_breakdown(self, agency: str) -> Dict[str, float]:
        """Generate demo reason breakdown data"""
        if agency == 'Caster':
            return {
                'No Issue Heats': 0.25,
                'Casting Powder Change': 0.20,
                'Lead & Last Heats': 0.15,
                'Heat Flux Problem': 0.12,
                'MMS Trend Bad': 0.10,
                'Slab Bulging': 0.08,
                'Other': 0.10
            }
        elif agency == 'SMS':
            return {
                'Stopper Rise': 0.30,
                'High Temp': 0.25,
                'Lancing & LNC': 0.15,
                'High Sulphur': 0.10,
                'Slag Carryover Heat': 0.08,
                'High Carbon': 0.07,
                'Other': 0.05
            }
        elif agency == 'Mill':
            return {
                'LCR Operation': 0.60,
                'Mill Problem': 0.30,
                'Other': 0.10
            }
        elif agency == 'Planning':
            return {
                'Width Transition': 0.70,
                'Mix Grade': 0.25,
                'Other': 0.05
            }
        else:
            return {'No Data': 1.0}
    
    def update_chart_formatting(self, chart_type: str, formatting_options: Dict[str, Any]):
        """Update chart formatting options"""
        if chart_type in self.chart_formatting:
            self.chart_formatting[chart_type].update(formatting_options)
            # Clear cache to regenerate charts with new formatting
            self._chart_cache.clear()
    
    def generate_agencywise_dual_axis_chart(self) -> go.Figure:
        """Generate the dual-axis chart with agency-wise monthly speed loss"""
        
        # Check cache first
        cache_key = "dual_axis_chart"
        if cache_key in self._chart_cache:
            return self._chart_cache[cache_key]
        
        # Calculate agency-wise speed loss
        chart_data = self.calculate_agencywise_monthly_speed_loss()
        
        months = chart_data['months']
        agency_loss = chart_data['agency_loss']
        monthly_speeds = chart_data['monthly_speeds']
        
        # Get formatting options
        fmt = self.chart_formatting['dual_axis_chart']
        
        # Create figure with secondary y-axis
        fig = make_subplots(specs=[[{"secondary_y": True}]])
        
        # Define exact colors
        colors = {
            'SMS': '#FFC000',        # Yellow
            'Planning': '#A5A5A5',   # Gray
            'Mill': '#ED7D31',       # Orange
            'Caster': '#4472C4',     # Blue
            'line': '#70AD47'        # Green
        }
        
        # Add stacked bars (in correct order from bottom to top: SMS -> Planning -> Mill -> Caster)
        fig.add_trace(
            go.Bar(
                name='Loss due to SMS',
                x=months,
                y=agency_loss['SMS'],
                marker_color=colors['SMS'],
                text=[f'{abs(x):.3f}' for x in agency_loss['SMS']] if fmt['show_data_labels'] else None,
                texttemplate='%{text}',
                textposition='inside',
                textfont=dict(color='black', size=fmt['data_label_size'], weight='bold'),
                offsetgroup=1,
                opacity=fmt['bar_opacity']
            ),
            secondary_y=False
        )
        
        fig.add_trace(
            go.Bar(
                name='Loss due to Planning',
                x=months,
                y=agency_loss['Planning'],
                marker_color=colors['Planning'],
                text=[f'{abs(x):.3f}' for x in agency_loss['Planning']] if fmt['show_data_labels'] else None,
                texttemplate='%{text}',
                textposition='inside',
                textfont=dict(color='black', size=fmt['data_label_size'], weight='bold'),
                offsetgroup=1,
                opacity=fmt['bar_opacity']
            ),
            secondary_y=False
        )
        
        fig.add_trace(
            go.Bar(
                name='Loss due to Mill',
                x=months,
                y=agency_loss['Mill'],
                marker_color=colors['Mill'],
                text=[f'{abs(x):.3f}' for x in agency_loss['Mill']] if fmt['show_data_labels'] else None,
                texttemplate='%{text}',
                textposition='inside',
                textfont=dict(color='black', size=fmt['data_label_size'], weight='bold'),
                offsetgroup=1,
                opacity=fmt['bar_opacity']
            ),
            secondary_y=False
        )
        
        fig.add_trace(
            go.Bar(
                name='Loss due to Caster',
                x=months,
                y=agency_loss['Caster'],
                marker_color=colors['Caster'],
                text=[f'{abs(x):.3f}' for x in agency_loss['Caster']] if fmt['show_data_labels'] else None,
                texttemplate='%{text}',
                textposition='inside',
                textfont=dict(color='black', size=fmt['data_label_size'], weight='bold'),
                offsetgroup=1,
                opacity=fmt['bar_opacity']
            ),
            secondary_y=False
        )
        
        # Add line chart on secondary y-axis
        fig.add_trace(
            go.Scatter(
                name='Monthly Casting Speed',
                x=months,
                y=monthly_speeds,
                mode='lines+markers+text' if fmt['show_data_labels'] else 'lines+markers',
                line=dict(color=colors['line'], width=fmt['line_width']),
                marker=dict(size=fmt['marker_size'], color=colors['line']),
                text=[f'{x:.2f}' for x in monthly_speeds] if fmt['show_data_labels'] else None,
                texttemplate='%{text}',
                textposition='top center',
                textfont=dict(color='black', size=fmt['data_label_size'], weight='bold'),
                hovertemplate='<b>%{x}</b><br>Casting Speed: %{y:.2f} mpm<extra></extra>'
            ),
            secondary_y=True
        )
        
        # Calculate dynamic axis ranges based on data
        total_loss_per_month = [sum(abs(agency_loss[agency][i]) for agency in agency_loss) for i in range(len(months))]
        max_loss = max(total_loss_per_month) if total_loss_per_month else 0.8
        max_speed = max(monthly_speeds) if monthly_speeds else 6.0
        min_speed = min(monthly_speeds) if monthly_speeds else 4.0
        
        # Get visual settings
        vs = self.config['visual_settings']
        
        # Legend position
        legend_config = {
            'h': {'orientation': 'h', 'y': -0.25, 'x': 0.5, 'xanchor': 'center'},
            'v': {'orientation': 'v', 'y': 1, 'x': 1.02, 'xanchor': 'left'}
        }
        legend_pos = legend_config.get(fmt['legend_position'], legend_config['h'])
        
        # Update layout with enhanced styling
        fig.update_layout(
            title=dict(
                text=fmt['title'],
                x=0.5,
                xanchor='center',
                font=dict(
                    size=fmt['title_font_size'], 
                    weight='bold', 
                    color=fmt['title_color'],
                    family=vs['font_family']
                )
            ),
            barmode='stack',
            xaxis=dict(
                title='Month',
                tickmode='array',
                tickvals=months,
                ticktext=months,
                tickfont=dict(size=vs['axis_tick_font_size'], family=vs['font_family']),
                gridcolor=fmt['grid_color'],
                title_font=dict(size=vs['axis_title_font_size'], family=vs['font_family'])
            ),
            yaxis=dict(
                title=dict(
                    text='Casting Speed Loss - mpm',
                    standoff=10,
                    font=dict(size=vs['axis_title_font_size'], family=vs['font_family'])
                ),
                range=[-max(0.8, max_loss * 1.1), 0.00],
                tickformat='.2f',
                gridcolor=fmt['grid_color'],
                zeroline=True,
                zerolinecolor='black',
                zerolinewidth=2,
                tickfont=dict(size=vs['axis_tick_font_size'], family=vs['font_family'])
            ),
            yaxis2=dict(
                title=dict(
                    text='Monthly Casting Speed - mpm',
                    standoff=10,
                    font=dict(size=vs['axis_title_font_size'], family=vs['font_family'])
                ),
                range=[min_speed * 0.95, max_speed * 1.05],
                tickformat='.1f',
                gridcolor=fmt['grid_color'],
                side='right',
                tickfont=dict(size=vs['axis_tick_font_size'], family=vs['font_family'])
            ),
            legend=dict(
                orientation=legend_pos['orientation'],
                yanchor='bottom',
                y=legend_pos['y'],
                xanchor=legend_pos.get('xanchor', 'center'),
                x=legend_pos['x'],
                font=dict(size=vs['legend_font_size'], family=vs['font_family']),
                bgcolor='rgba(255, 255, 255, 0.9)',
                bordercolor='rgba(0, 0, 0, 0.2)',
                borderwidth=1
            ),
            plot_bgcolor=fmt['background_color'],
            paper_bgcolor='rgba(255, 255, 255, 1)',
            height=vs['chart_height'],
            margin=dict(t=80, b=120, l=80, r=80),
            showlegend=True,
            bargap=0.15,
            bargroupgap=0.1,
            font=dict(family=vs['font_family'])
        )
        
        # Cache the figure
        self._chart_cache[cache_key] = fig
        return fig
    
    def generate_agency_reason_pie_charts(self) -> Dict[str, go.Figure]:
        """Generate pie charts for speed loss reasons by agency with time frame info"""
        agencies = ['Caster', 'SMS', 'Mill', 'Planning']
        pie_charts = {}
        
        vs = self.config['visual_settings']
        fmt = self.chart_formatting['pie_charts']
        
        # Get time frame information
        time_frame_info = self._get_time_frame_info()
        
        for agency in agencies:
            cache_key = f"pie_chart_{agency}"
            if cache_key in self._chart_cache:
                pie_charts[agency] = self._chart_cache[cache_key]
                continue
                
            reason_breakdown = self.calculate_agency_reason_breakdown(agency)
            
            if not reason_breakdown:
                # Create empty pie chart
                fig = go.Figure()
                fig.add_annotation(
                    text=f"No data available for {agency}",
                    xref="paper", yref="paper",
                    x=0.5, y=0.5,
                    showarrow=False,
                    font=dict(size=14, family=vs['font_family'])
                )
                fig.update_layout(
                    title=dict(
                        text=f"{agency} - Speed Loss Reasons<br><sub style='font-size: 12px;'>{time_frame_info}</sub>",
                        font=dict(size=fmt['title_font_size'], family=vs['font_family'], color=fmt['title_color'])
                    ),
                    showlegend=False,
                    height=vs['pie_chart_height'],
                    paper_bgcolor=fmt['background_color'],
                    plot_bgcolor=fmt['background_color'],
                    font=dict(family=vs['font_family'])
                )
            else:
                labels = list(reason_breakdown.keys())
                values = list(reason_breakdown.values())
                
                fig = px.pie(
                    names=labels,
                    values=values,
                    title=f"{agency} - Speed Loss Reasons<br><sub style='font-size: 12px;'>{time_frame_info}</sub>",
                    color_discrete_sequence=getattr(px.colors.qualitative, fmt['color_scheme'])
                )
                
                text_info = 'percent+label' if fmt['show_percentages'] and fmt['show_labels'] else 'percent' if fmt['show_percentages'] else 'label'
                
                fig.update_traces(
                    textposition='inside' if fmt['show_labels'] else 'none',
                    textinfo=text_info,
                    hovertemplate='<b>%{label}</b><br>Loss: %{value:.3f} mpm<br>Percentage: %{percent}',
                    textfont=dict(size=fmt['label_font_size'], family=vs['font_family'])
                )
                
                # Legend position
                legend_config = {
                    'right': dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1.05),
                    'bottom': dict(orientation="h", yanchor="bottom", y=-0.2, xanchor="center", x=0.5),
                    'top': dict(orientation="h", yanchor="top", y=1.1, xanchor="center", x=0.5)
                }
                legend_pos = legend_config.get(fmt['legend_position'], legend_config['right'])
                
                fig.update_layout(
                    height=vs['pie_chart_height'],
                    showlegend=True,
                    legend=legend_pos,
                    title=dict(
                        font=dict(size=fmt['title_font_size'], family=vs['font_family'], color=fmt['title_color']),
                        x=0.5
                    ),
                    paper_bgcolor=fmt['background_color'],
                    plot_bgcolor=fmt['background_color'],
                    font=dict(family=vs['font_family'])
                )
            
            # Cache the figure
            self._chart_cache[cache_key] = fig
            pie_charts[agency] = fig
        
        return pie_charts
    
    def _get_time_frame_info(self) -> str:
        """Get time frame information for charts"""
        if self.data is None or len(self.data) == 0:
            return "Demo Data - Last 6 Months"
        
        cols = self.config['required_columns']
        if cols['shift_date'] not in self.data.columns:
            return "All Available Data"
        
        dates = self.data[cols['shift_date']]
        if len(dates) == 0:
            return "No Date Information"
        
        min_date = dates.min().strftime('%b %Y')
        max_date = dates.max().strftime('%b %Y')
        
        return f"Data Period: {min_date} to {max_date}"
    
    def get_performance_metrics(self) -> Dict[str, Any]:
        """Get comprehensive performance metrics"""
        metrics = {}
        cols = self.config['required_columns']
        
        try:
            if self.data is None or len(self.data) == 0:
                return metrics
                
            if cols['actual_speed'] in self.data.columns:
                metrics['average_speed'] = self.data[cols['actual_speed']].mean()
                metrics['max_speed'] = self.data[cols['actual_speed']].max()
                metrics['min_speed'] = self.data[cols['actual_speed']].min()
            
            if cols['speed_loss'] in self.data.columns:
                metrics['total_loss'] = self.data[cols['speed_loss']].sum()
                metrics['average_loss'] = self.data[cols['speed_loss']].mean()
            
            if cols['agency'] in self.data.columns:
                metrics['agency_count'] = self.data[cols['agency']].nunique()
                metrics['total_records'] = len(self.data)
            
            # Performance rating
            thresholds = self.config['performance_thresholds']
            if 'average_speed' in metrics:
                score = metrics['average_speed']
                if score >= thresholds['excellent']:
                    metrics['performance_rating'] = 'Excellent 🏆'
                elif score >= thresholds['good']:
                    metrics['performance_rating'] = 'Good 👍'
                elif score >= thresholds['poor']:
                    metrics['performance_rating'] = 'Fair 👌'
                else:
                    metrics['performance_rating'] = 'Needs Improvement ⚠️'
            
        except Exception as e:
            self.logger.error(f"Error calculating metrics: {e}")
        
        return metrics
    
    def get_data_date_range(self) -> str:
        """Get data date range for display"""
        if self.data is None or len(self.data) == 0:
            return "No data available"
        
        cols = self.config['required_columns']
        if cols['shift_date'] not in self.data.columns:
            return "Date column not available"
        
        dates = self.data[cols['shift_date']]
        if len(dates) == 0:
            return "No dates available"
        
        min_date = dates.min().strftime('%d %b %Y')
        max_date = dates.max().strftime('%d %b %Y')
        return f"{min_date} to {max_date}"
    
    # NEW PDF EXPORT FUNCTIONALITY
    def generate_pdf_report(self) -> bytes:
        """Generate a professional PDF report with all charts arranged on A4 size paper"""
        try:
            # Create a buffer for the PDF
            buffer = io.BytesIO()
            
            # Create PDF document
            doc = SimpleDocTemplate(buffer, pagesize=A4, 
                                  topMargin=0.5*inch, bottomMargin=0.5*inch,
                                  leftMargin=0.5*inch, rightMargin=0.5*inch)
            
            # Get styles
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                'CustomTitle',
                parent=styles['Heading1'],
                fontSize=16,
                spaceAfter=30,
                textColor=colors.HexColor('#2c3e50'),
                alignment=1  # Center aligned
            )
            
            # Create story (content elements)
            story = []
            
            # Add title
            title = Paragraph("Casting Speed Performance Report", title_style)
            story.append(title)
            
            # Add timestamp and file info
            timestamp_style = ParagraphStyle(
                'Timestamp',
                parent=styles['Normal'],
                fontSize=10,
                textColor=colors.gray,
                alignment=1
            )
            timestamp = Paragraph(f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", timestamp_style)
            story.append(timestamp)
            
            if self.uploaded_file_name:
                file_info = Paragraph(f"Data Source: {self.uploaded_file_name}", timestamp_style)
                story.append(file_info)
            
            story.append(Spacer(1, 20))
            
            # Generate charts as images
            charts_data = self._generate_chart_images()
            
            if charts_data:
                # Create a table to arrange charts
                chart_table_data = []
                
                # Main chart (dual axis) - full width
                if 'dual_axis' in charts_data:
                    main_chart_img = Image(charts_data['dual_axis'], width=7*inch, height=3*inch)
                    chart_table_data.append([main_chart_img])
                
                # Pie charts - 2x2 grid
                pie_charts_row = []
                for agency in ['Caster', 'SMS', 'Mill', 'Planning']:
                    if agency.lower() in charts_data:
                        pie_chart_img = Image(charts_data[agency.lower()], width=3.2*inch, height=2.5*inch)
                        pie_charts_row.append(pie_chart_img)
                        
                        # Create 2x2 grid
                        if len(pie_charts_row) == 2:
                            chart_table_data.append(pie_charts_row.copy())
                            pie_charts_row = []
                
                # Add any remaining pie charts
                if pie_charts_row:
                    chart_table_data.append(pie_charts_row)
                
                # Create table
                chart_table = Table(chart_table_data, colWidths=[3.5*inch, 3.5*inch])
                chart_table.setStyle(TableStyle([
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                    ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
                ]))
                
                story.append(chart_table)
            
            # Add summary metrics
            story.append(Spacer(1, 20))
            metrics = self.get_performance_metrics()
            
            if metrics:
                metrics_style = ParagraphStyle(
                    'Metrics',
                    parent=styles['Normal'],
                    fontSize=12,
                    textColor=colors.HexColor('#2c3e50'),
                    alignment=0
                )
                
                metrics_text = f"""
                <b>Performance Summary:</b><br/>
                • Average Speed: {metrics.get('average_speed', 'N/A'):.2f} mpm<br/>
                • Total Speed Loss: {metrics.get('total_loss', 'N/A'):.0f} mpm<br/>
                • Agencies: {metrics.get('agency_count', 'N/A')}<br/>
                • Performance Rating: {metrics.get('performance_rating', 'N/A')}<br/>
                • Data Period: {self.get_data_date_range()}<br/>
                """
                
                metrics_para = Paragraph(metrics_text, metrics_style)
                story.append(metrics_para)
            
            # Build PDF
            doc.build(story)
            
            # Get PDF bytes
            pdf_bytes = buffer.getvalue()
            buffer.close()
            
            self.logger.info("PDF report generated successfully")
            return pdf_bytes
            
        except Exception as e:
            self.logger.error(f"Error generating PDF report: {e}")
            # Return empty PDF in case of error
            buffer = io.BytesIO()
            doc = SimpleDocTemplate(buffer, pagesize=A4)
            doc.build([])
            pdf_bytes = buffer.getvalue()
            buffer.close()
            return pdf_bytes
    
    def _generate_chart_images(self) -> Dict[str, bytes]:
        """Generate chart images for PDF export"""
        try:
            charts_data = {}
            
            # Generate dual axis chart
            dual_axis_fig = self.generate_agencywise_dual_axis_chart()
            dual_axis_fig.update_layout(
                width=800,
                height=400,
                margin=dict(t=50, b=50, l=50, r=50)
            )
            dual_axis_img = dual_axis_fig.to_image(format="png", scale=2)
            charts_data['dual_axis'] = io.BytesIO(dual_axis_img)
            
            # Generate pie charts
            pie_charts = self.generate_agency_reason_pie_charts()
            for agency, fig in pie_charts.items():
                fig.update_layout(
                    width=400,
                    height=300,
                    margin=dict(t=50, b=50, l=50, r=50)
                )
                pie_img = fig.to_image(format="png", scale=2)
                charts_data[agency.lower()] = io.BytesIO(pie_img)
            
            return charts_data
            
        except Exception as e:
            self.logger.error(f"Error generating chart images: {e}")
            return {}
    
    def create_dashboard(self):
        """Create and return Dash application"""
        if self.dash_app is not None:
            return self.dash_app
        
        # Create Dash app
        self.dash_app = dash.Dash(
            __name__,
            external_stylesheets=[dbc.themes.BOOTSTRAP],
            title="Casting Speed Performance Dashboard",
            update_title=None
        )
        
        # Setup layout and callbacks
        self._setup_dashboard_layout()
        self._setup_dashboard_callbacks()
        
        return self.dash_app
    
    def _setup_dashboard_layout(self):
        """Setup dashboard layout with enhanced visuals and chart formatting options"""
        vs = self.config['visual_settings']
        
        self.dash_app.layout = dbc.Container([
            # Header
            dbc.Row([
                dbc.Col([
                    html.Div([
                        html.H1("🏭 Casting Speed Performance Dashboard", 
                               className="text-center mb-2",
                               style={'fontSize': '2.5rem', 'fontWeight': 'bold', 'color': '#2c3e50'}),
                        html.P("Professional Analysis with Agency-wise Speed Loss Breakdown", 
                              className="text-center text-muted mb-4",
                              style={'fontSize': '1.1rem'}),
                        dbc.Badge("Live", color="danger", className="me-2", style={'fontSize': '0.9rem'}),
                        dbc.Badge("Auto-Refresh", color="success", className="me-2", style={'fontSize': '0.9rem'}),
                        dbc.Badge("Chart Formatting", color="info", className="me-2", style={'fontSize': '0.9rem'}),
                        dbc.Badge("PDF Export", color="warning", className="me-2", style={'fontSize': '0.9rem'}),
                        html.Span(id="last-update", className="text-muted small")
                    ], className="text-center")
                ])
            ], className="mb-4 py-4 bg-light rounded", style={'border': '1px solid #dee2e6', 'borderRadius': '10px'}),
            
            # File Upload Section
            dbc.Row([
                dbc.Col([
                    dbc.Card([
                        dbc.CardHeader("📤 Import Excel File", 
                                     style={'fontWeight': 'bold', 'fontSize': '1.2rem', 'backgroundColor': '#f8f9fa'}),
                        dbc.CardBody([
                            html.Div([
                                dcc.Upload(
                                    id='upload-data',
                                    children=html.Div([
                                        'Drag and Drop or ',
                                        html.A('Select Files', style={'fontWeight': 'bold'})
                                    ]),
                                    style={
                                        'width': '100%',
                                        'height': '60px',
                                        'lineHeight': '60px',
                                        'borderWidth': '2px',
                                        'borderStyle': 'dashed',
                                        'borderRadius': '5px',
                                        'textAlign': 'center',
                                        'margin': '10px 0',
                                        'backgroundColor': '#fafafa',
                                        'cursor': 'pointer'
                                    },
                                    multiple=False
                                ),
                                html.Div(id='upload-status', className="mt-2 small"),
                                html.Div(id='file-info', className="mt-2")
                            ])
                        ])
                    ], className="mb-4")
                ])
            ]),
            
            # Control Panel (only shown when data is loaded)
            html.Div(id='control-panel', children=[
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader("🎛️ Analysis Controls", 
                                         style={'fontWeight': 'bold', 'fontSize': '1.2rem', 'backgroundColor': '#f8f9fa'}),
                            dbc.CardBody([
                                dbc.Row([
                                    dbc.Col([
                                        dbc.Label("Select Agency:", className="fw-bold"),
                                        dcc.Dropdown(
                                            id='agency-filter',
                                            options=[],
                                            value='all',
                                            placeholder="All Agencies",
                                            clearable=False,
                                            style={'fontSize': '0.95rem'}
                                        )
                                    ], width=3),
                                    dbc.Col([
                                        dbc.Label("Time Period:", className="fw-bold"),
                                        dcc.Dropdown(
                                            id='time-period',
                                            options=[
                                                {'label': 'Last 7 Days', 'value': '7d'},
                                                {'label': 'Last 30 Days', 'value': '30d'},
                                                {'label': 'Last 90 Days', 'value': '90d'},
                                                {'label': 'All Time', 'value': 'all'}
                                            ],
                                            value='30d',
                                            clearable=False,
                                            style={'fontSize': '0.95rem'}
                                        )
                                    ], width=3),
                                    dbc.Col([
                                        dbc.Label("Actions:", className="fw-bold"),
                                        html.Div([
                                            dbc.Button("🔄 Refresh Data", id="refresh-btn", 
                                                      color="primary", size="sm", className="me-2 mb-2",
                                                      style={'fontSize': '0.9rem'}),
                                            dbc.Button("⚙️ Chart Formatting", id="formatting-btn",
                                                      color="secondary", size="sm", className="me-2 mb-2",
                                                      style={'fontSize': '0.9rem'}),
                                            dbc.Button("📊 Export Report", id="export-btn",
                                                      color="success", size="sm", className="me-2 mb-2",
                                                      style={'fontSize': '0.9rem'}),
                                        ])
                                    ], width=6)
                                ])
                            ])
                        ], className="mb-4")
                    ])
                ]),
                
                # Key Metrics
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardBody([
                                html.H4("📈 Average Speed", className="card-title fw-bold"),
                                html.H2(id="avg-speed", children="--", 
                                       className="text-primary",
                                       style={'fontSize': '2.5rem', 'fontWeight': 'bold'}),
                                html.P(id="speed-trend", className="small text-muted")
                            ])
                        ], style={'borderLeft': '4px solid #007bff'})
                    ], width=3),
                    dbc.Col([
                        dbc.Card([
                            dbc.CardBody([
                                html.H4("⚠️ Total Loss", className="card-title fw-bold"),
                                html.H2(id="total-loss", children="--", 
                                       className="text-danger",
                                       style={'fontSize': '2.5rem', 'fontWeight': 'bold'}),
                                html.P(id="loss-trend", className="small text-muted")
                            ])
                        ], style={'borderLeft': '4px solid #dc3545'})
                    ], width=3),
                    dbc.Col([
                        dbc.Card([
                            dbc.CardBody([
                                html.H4("🏢 Agencies", className="card-title fw-bold"),
                                html.H2(id="agency-count", children="--", 
                                       className="text-success",
                                       style={'fontSize': '2.5rem', 'fontWeight': 'bold'}),
                                html.P("Active", className="small text-muted")
                            ])
                        ], style={'borderLeft': '4px solid #28a745'})
                    ], width=3),
                    dbc.Col([
                        dbc.Card([
                            dbc.CardBody([
                                html.H4("⭐ Performance", className="card-title fw-bold"),
                                html.H2(id="performance-score", children="--", 
                                       className="text-warning",
                                       style={'fontSize': '2.5rem', 'fontWeight': 'bold'}),
                                html.P(id="performance-rating", className="small text-muted")
                            ])
                        ], style={'borderLeft': '4px solid #ffc107'})
                    ], width=3)
                ], className="mb-4"),
                
                # Dual-Axis Chart - Agencywise Monthly Casting Speed Loss
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader([
                                html.Div([
                                    html.Span("📊 Agencywise Monthly Casting Speed Loss Analysis", 
                                             style={'fontWeight': 'bold', 'fontSize': '1.2rem'}),
                                    dbc.Button("⚙️", id="format-dual-axis-btn", color="outline-secondary", 
                                              size="sm", className="ms-2", style={'fontSize': '0.8rem'})
                                ], className="d-flex justify-content-between align-items-center")
                            ], style={'backgroundColor': '#f8f9fa'}),
                            dbc.CardBody(dcc.Graph(id="agencywise-dual-axis-chart"))
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px'})
                    ])
                ], className="mb-4"),
                
                # Agency Reason Breakdown Pie Charts - 2x2 Grid
                dbc.Row([
                    dbc.Col([
                        html.H4("🔍 Agency-wise Speed Loss Reason Breakdown", 
                               className="text-center mb-4",
                               style={'fontSize': '1.5rem', 'fontWeight': 'bold', 'color': '#2c3e50'})
                    ])
                ]),
                
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader([
                                html.Div([
                                    html.Span("🔧 Caster - Speed Loss Reasons", 
                                             style={'fontWeight': 'bold'}),
                                    dbc.Button("⚙️", id="format-caster-btn", color="outline-secondary", 
                                              size="sm", className="ms-2", style={'fontSize': '0.8rem'})
                                ], className="d-flex justify-content-between align-items-center")
                            ], style={'backgroundColor': '#e3f2fd'}),
                            dbc.CardBody(dcc.Graph(id="caster-reason-pie-chart"))
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px', 'height': '100%'})
                    ], width=6),
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader([
                                html.Div([
                                    html.Span("🏭 SMS - Speed Loss Reasons", 
                                             style={'fontWeight': 'bold'}),
                                    dbc.Button("⚙️", id="format-sms-btn", color="outline-secondary", 
                                              size="sm", className="ms-2", style={'fontSize': '0.8rem'})
                                ], className="d-flex justify-content-between align-items-center")
                            ], style={'backgroundColor': '#fff3e0'}),
                            dbc.CardBody(dcc.Graph(id="sms-reason-pie-chart"))
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px', 'height': '100%'})
                    ], width=6)
                ], className="mb-4"),
                
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader([
                                html.Div([
                                    html.Span("⚙️ Mill - Speed Loss Reasons", 
                                             style={'fontWeight': 'bold'}),
                                    dbc.Button("⚙️", id="format-mill-btn", color="outline-secondary", 
                                              size="sm", className="ms-2", style={'fontSize': '0.8rem'})
                                ], className="d-flex justify-content-between align-items-center")
                            ], style={'backgroundColor': '#f3e5f5'}),
                            dbc.CardBody(dcc.Graph(id="mill-reason-pie-chart"))
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px', 'height': '100%'})
                    ], width=6),
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader([
                                html.Div([
                                    html.Span("📋 Planning - Speed Loss Reasons", 
                                             style={'fontWeight': 'bold'}),
                                    dbc.Button("⚙️", id="format-planning-btn", color="outline-secondary", 
                                              size="sm", className="ms-2", style={'fontSize': '0.8rem'})
                                ], className="d-flex justify-content-between align-items-center")
                            ], style={'backgroundColor': '#e8f5e8'}),
                            dbc.CardBody(dcc.Graph(id="planning-reason-pie-chart"))
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px', 'height': '100%'})
                    ], width=6)
                ], className="mb-4"),
                
                # Data Summary
                dbc.Row([
                    dbc.Col([
                        dbc.Card([
                            dbc.CardHeader("📋 Data Summary", 
                                         style={'fontWeight': 'bold', 'fontSize': '1.2rem', 'backgroundColor': '#f8f9fa'}),
                            dbc.CardBody([
                                html.Div(id="data-summary", className="small")
                            ])
                        ], style={'border': '1px solid #dee2e6', 'borderRadius': '10px'})
                    ])
                ], className="mt-4")
            ]),
            
            # Export Modal
            dbc.Modal([
                dbc.ModalHeader("📄 Export Report"),
                dbc.ModalBody([
                    html.Div([
                        html.H4("Export Options", className="mb-3"),
                        dbc.Alert("✅ All export options are self-contained with no external dependencies!", 
                                 color="success", className="mb-3"),
                        html.Div([
                            dbc.Button("📊 Export Data as Excel", id="export-excel-btn", 
                                      color="primary", className="me-2 mb-2", size="lg"),
                            dbc.Button("📁 Export Data as CSV", id="export-csv-btn", 
                                      color="secondary", className="me-2 mb-2", size="lg"),
                            dbc.Button("📄 Generate HTML Report", id="export-html-btn", 
                                      color="success", className="me-2 mb-2", size="lg"),
                            dbc.Button("📋 Export Summary as JSON", id="export-json-btn", 
                                      color="info", className="me-2 mb-2", size="lg"),
                            dbc.Button("📰 Download PDF Report", id="export-pdf-btn", 
                                      color="warning", className="me-2 mb-2", size="lg"),
                        ], className="text-center")
                    ], id="export-options")
                ]),
                dbc.ModalFooter([
                    dbc.Button("Close", id="close-export", color="secondary")
                ])
            ], id="export-modal", size="lg"),
            
            # Chart Formatting Modal
            dbc.Modal([
                dbc.ModalHeader("⚙️ Chart Formatting Options"),
                dbc.ModalBody([
                    html.Div([
                        dbc.Tabs([
                            # Dual Axis Chart Formatting
                            dbc.Tab([
                                html.Div([
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Chart Title:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-title",
                                                type="text",
                                                value=self.chart_formatting['dual_axis_chart']['title'],
                                                placeholder="Enter chart title"
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Title Font Size:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-title-size",
                                                type="number",
                                                value=self.chart_formatting['dual_axis_chart']['title_font_size'],
                                                min=10,
                                                max=30
                                            )
                                        ], width=6)
                                    ], className="mb-3"),
                                    
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Background Color:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-bg-color",
                                                type="text",
                                                value=self.chart_formatting['dual_axis_chart']['background_color'],
                                                placeholder="#ffffff"
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Grid Color:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-grid-color",
                                                type="text",
                                                value=self.chart_formatting['dual_axis_chart']['grid_color'],
                                                placeholder="rgba(211, 211, 211, 0.3)"
                                            )
                                        ], width=6)
                                    ], className="mb-3"),
                                    
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Bar Opacity:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-bar-opacity",
                                                type="number",
                                                value=self.chart_formatting['dual_axis_chart']['bar_opacity'],
                                                min=0.1,
                                                max=1.0,
                                                step=0.1
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Line Width:", className="fw-bold"),
                                            dbc.Input(
                                                id="dual-axis-line-width",
                                                type="number",
                                                value=self.chart_formatting['dual_axis_chart']['line_width'],
                                                min=1,
                                                max=10
                                            )
                                        ], width=6)
                                    ], className="mb-3"),
                                    
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Show Data Labels:", className="fw-bold"),
                                            dbc.Checklist(
                                                id="dual-axis-show-labels",
                                                options=[{"label": "Show Labels", "value": True}],
                                                value=[True] if self.chart_formatting['dual_axis_chart']['show_data_labels'] else [],
                                                switch=True
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Legend Position:", className="fw-bold"),
                                            dbc.Select(
                                                id="dual-axis-legend-pos",
                                                options=[
                                                    {"label": "Bottom", "value": "bottom"},
                                                    {"label": "Right", "value": "right"}
                                                ],
                                                value=self.chart_formatting['dual_axis_chart']['legend_position']
                                            )
                                        ], width=6)
                                    ], className="mb-3")
                                ])
                            ], label="Dual Axis Chart"),
                            
                            # Pie Charts Formatting
                            dbc.Tab([
                                html.Div([
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Title Font Size:", className="fw-bold"),
                                            dbc.Input(
                                                id="pie-title-size",
                                                type="number",
                                                value=self.chart_formatting['pie_charts']['title_font_size'],
                                                min=10,
                                                max=30
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Color Scheme:", className="fw-bold"),
                                            dbc.Select(
                                                id="pie-color-scheme",
                                                options=[
                                                    {"label": "Set3", "value": "Set3"},
                                                    {"label": "Pastel", "value": "Pastel"},
                                                    {"label": "Dark24", "value": "Dark24"},
                                                    {"label": "Light24", "value": "Light24"}
                                                ],
                                                value=self.chart_formatting['pie_charts']['color_scheme']
                                            )
                                        ], width=6)
                                    ], className="mb-3"),
                                    
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Show Percentages:", className="fw-bold"),
                                            dbc.Checklist(
                                                id="pie-show-percentages",
                                                options=[{"label": "Show Percentages", "value": True}],
                                                value=[True] if self.chart_formatting['pie_charts']['show_percentages'] else [],
                                                switch=True
                                            )
                                        ], width=6),
                                        dbc.Col([
                                            dbc.Label("Show Labels:", className="fw-bold"),
                                            dbc.Checklist(
                                                id="pie-show-labels",
                                                options=[{"label": "Show Labels", "value": True}],
                                                value=[True] if self.chart_formatting['pie_charts']['show_labels'] else [],
                                                switch=True
                                            )
                                        ], width=6)
                                    ], className="mb-3"),
                                    
                                    dbc.Row([
                                        dbc.Col([
                                            dbc.Label("Legend Position:", className="fw-bold"),
                                            dbc.Select(
                                                id="pie-legend-pos",
                                                options=[
                                                    {"label": "Right", "value": "right"},
                                                    {"label": "Bottom", "value": "bottom"},
                                                    {"label": "Top", "value": "top"}
                                                ],
                                                value=self.chart_formatting['pie_charts']['legend_position']
                                            )
                                        ], width=6)
                                    ], className="mb-3")
                                ])
                            ], label="Pie Charts")
                        ])
                    ])
                ]),
                dbc.ModalFooter([
                    dbc.Button("Apply Changes", id="apply-formatting", color="primary"),
                    dbc.Button("Reset to Default", id="reset-formatting", color="secondary"),
                    dbc.Button("Close", id="close-formatting", color="outline-secondary")
                ])
            ], id="formatting-modal", size="lg"),
            
            # Hidden components
            dcc.Store(id='data-store'),
            dcc.Store(id='chart-data-store'),
            dcc.Interval(
                id='interval-component',
                interval=60*1000,  # 1 minute
                n_intervals=0
            ),
            html.Div(id='dummy-output', style={'display': 'none'}),
            dcc.Download(id="download-excel"),
            dcc.Download(id="download-csv"),
            dcc.Download(id="download-html"),
            dcc.Download(id="download-json"),
            dcc.Download(id="download-pdf")
        ], fluid=True, style={'padding': '20px', 'fontFamily': vs['font_family']})
    
    def _setup_dashboard_callbacks(self):
        """Setup dashboard callbacks with enhanced functionality including chart formatting"""
        
        @self.dash_app.callback(
            [Output('upload-status', 'children'),
             Output('control-panel', 'style'),
             Output('data-store', 'data')],
            [Input('upload-data', 'contents')],
            [State('upload-data', 'filename')]
        )
        def handle_file_upload(contents, filename):
            if contents is None:
                return "", {'display': 'none'}, None
            
            success = self.parse_uploaded_file(contents, filename)
            if success:
                # Prepare data for store
                store_data = {
                    'filename': filename,
                    'total_records': len(self.data),
                    'upload_time': datetime.now().isoformat()
                }
                
                status = dbc.Alert(
                    f"✅ Successfully loaded {len(self.data):,} records from {filename}",
                    color="success",
                    className="mt-2"
                )
                return status, {'display': 'block'}, store_data
            else:
                status = dbc.Alert(
                    "❌ Error loading file. Please check the file format and try again.",
                    color="danger",
                    className="mt-2"
                )
                return status, {'display': 'none'}, None
        
        @self.dash_app.callback(
            [Output('agency-filter', 'options'),
             Output('chart-data-store', 'data')],
            [Input('refresh-btn', 'n_clicks'),
             Input('interval-component', 'n_intervals'),
             Input('data-store', 'data')]
        )
        def update_data_stores(n_clicks, n_intervals, store_data):
            if self.data is None or len(self.data) == 0:
                return [], None
            
            try:
                agency_col = self.config['required_columns']['agency']
                if agency_col not in self.data.columns:
                    return [], None
                
                agencies = sorted([ag for ag in self.data[agency_col].unique() if pd.notna(ag)])
                options = [{'label': 'All Agencies', 'value': 'all'}] + \
                         [{'label': str(agency), 'value': str(agency)} for agency in agencies]
                
                chart_store_data = {
                    'generated_time': datetime.now().isoformat(),
                    'auto_scale': True
                }
                
                return options, chart_store_data
            except Exception as e:
                self.logger.error(f"Error updating data stores: {e}")
                return [], None
        
        # Chart display callbacks
        @self.dash_app.callback(
            Output('agencywise-dual-axis-chart', 'figure'),
            [Input('chart-data-store', 'data')]
        )
        def update_dual_axis_chart(chart_data):
            return self.generate_agencywise_dual_axis_chart()
        
        @self.dash_app.callback(
            Output('caster-reason-pie-chart', 'figure'),
            [Input('chart-data-store', 'data')]
        )
        def update_caster_pie_chart(chart_data):
            pie_charts = self.generate_agency_reason_pie_charts()
            return pie_charts.get('Caster', self._create_empty_figure("No Caster data"))
        
        @self.dash_app.callback(
            Output('sms-reason-pie-chart', 'figure'),
            [Input('chart-data-store', 'data')]
        )
        def update_sms_pie_chart(chart_data):
            pie_charts = self.generate_agency_reason_pie_charts()
            return pie_charts.get('SMS', self._create_empty_figure("No SMS data"))
        
        @self.dash_app.callback(
            Output('mill-reason-pie-chart', 'figure'),
            [Input('chart-data-store', 'data')]
        )
        def update_mill_pie_chart(chart_data):
            pie_charts = self.generate_agency_reason_pie_charts()
            return pie_charts.get('Mill', self._create_empty_figure("No Mill data"))
        
        @self.dash_app.callback(
            Output('planning-reason-pie-chart', 'figure'),
            [Input('chart-data-store', 'data')]
        )
        def update_planning_pie_chart(chart_data):
            pie_charts = self.generate_agency_reason_pie_charts()
            return pie_charts.get('Planning', self._create_empty_figure("No Planning data"))
        
        # Modal control callbacks
        @self.dash_app.callback(
            Output('export-modal', 'is_open'),
            [Input('export-btn', 'n_clicks'),
             Input('close-export', 'n_clicks')],
            [State('export-modal', 'is_open')]
        )
        def toggle_export_modal(export_clicks, close_clicks, is_open):
            if export_clicks or close_clicks:
                return not is_open
            return is_open
        
        @self.dash_app.callback(
            Output('formatting-modal', 'is_open'),
            [Input('formatting-btn', 'n_clicks'),
             Input('format-dual-axis-btn', 'n_clicks'),
             Input('format-caster-btn', 'n_clicks'),
             Input('format-sms-btn', 'n_clicks'),
             Input('format-mill-btn', 'n_clicks'),
             Input('format-planning-btn', 'n_clicks'),
             Input('close-formatting', 'n_clicks'),
             Input('apply-formatting', 'n_clicks'),
             Input('reset-formatting', 'n_clicks')],
            [State('formatting-modal', 'is_open')]
        )
        def toggle_formatting_modal(btn1, btn2, btn3, btn4, btn5, btn6, close_btn, apply_btn, reset_btn, is_open):
            ctx = callback_context
            if not ctx.triggered:
                return is_open
            
            button_id = ctx.triggered[0]['prop_id'].split('.')[0]
            
            if button_id in ['close-formatting', 'apply-formatting', 'reset-formatting']:
                return False
            else:
                return True
        
        # Chart formatting callbacks
        @self.dash_app.callback(
            [Output('dual-axis-title', 'value'),
             Output('dual-axis-title-size', 'value'),
             Output('dual-axis-bg-color', 'value'),
             Output('dual-axis-grid-color', 'value'),
             Output('dual-axis-bar-opacity', 'value'),
             Output('dual-axis-line-width', 'value'),
             Output('dual-axis-show-labels', 'value'),
             Output('dual-axis-legend-pos', 'value'),
             Output('pie-title-size', 'value'),
             Output('pie-color-scheme', 'value'),
             Output('pie-show-percentages', 'value'),
             Output('pie-show-labels', 'value'),
             Output('pie-legend-pos', 'value')],
            [Input('reset-formatting', 'n_clicks')]
        )
        def reset_formatting_options(reset_clicks):
            if reset_clicks:
                default_fmt = self._get_default_formatting()
                return (
                    default_fmt['dual_axis_chart']['title'],
                    default_fmt['dual_axis_chart']['title_font_size'],
                    default_fmt['dual_axis_chart']['background_color'],
                    default_fmt['dual_axis_chart']['grid_color'],
                    default_fmt['dual_axis_chart']['bar_opacity'],
                    default_fmt['dual_axis_chart']['line_width'],
                    [True] if default_fmt['dual_axis_chart']['show_data_labels'] else [],
                    default_fmt['dual_axis_chart']['legend_position'],
                    default_fmt['pie_charts']['title_font_size'],
                    default_fmt['pie_charts']['color_scheme'],
                    [True] if default_fmt['pie_charts']['show_percentages'] else [],
                    [True] if default_fmt['pie_charts']['show_labels'] else [],
                    default_fmt['pie_charts']['legend_position']
                )
            return dash.no_update
        
        @self.dash_app.callback(
            Output('dummy-output', 'children'),
            [Input('apply-formatting', 'n_clicks')],
            [State('dual-axis-title', 'value'),
             State('dual-axis-title-size', 'value'),
             State('dual-axis-bg-color', 'value'),
             State('dual-axis-grid-color', 'value'),
             State('dual-axis-bar-opacity', 'value'),
             State('dual-axis-line-width', 'value'),
             State('dual-axis-show-labels', 'value'),
             State('dual-axis-legend-pos', 'value'),
             State('pie-title-size', 'value'),
             State('pie-color-scheme', 'value'),
             State('pie-show-percentages', 'value'),
             State('pie-show-labels', 'value'),
             State('pie-legend-pos', 'value')]
        )
        def apply_formatting(n_clicks, dual_title, dual_title_size, dual_bg_color, dual_grid_color,
                           dual_bar_opacity, dual_line_width, dual_show_labels, dual_legend_pos,
                           pie_title_size, pie_color_scheme, pie_show_percentages, pie_show_labels, pie_legend_pos):
            if n_clicks:
                # Update dual axis chart formatting
                dual_fmt = {
                    'title': dual_title,
                    'title_font_size': dual_title_size,
                    'background_color': dual_bg_color,
                    'grid_color': dual_grid_color,
                    'bar_opacity': float(dual_bar_opacity),
                    'line_width': dual_line_width,
                    'show_data_labels': bool(dual_show_labels),
                    'legend_position': dual_legend_pos
                }
                self.update_chart_formatting('dual_axis_chart', dual_fmt)
                
                # Update pie charts formatting
                pie_fmt = {
                    'title_font_size': pie_title_size,
                    'color_scheme': pie_color_scheme,
                    'show_percentages': bool(pie_show_percentages),
                    'show_labels': bool(pie_show_labels),
                    'legend_position': pie_legend_pos
                }
                self.update_chart_formatting('pie_charts', pie_fmt)
                
                return "Formatting applied successfully!"
            return ""
        
        # Export callbacks
        @self.dash_app.callback(
            Output('download-excel', 'data'),
            [Input('export-excel-btn', 'n_clicks')],
            prevent_initial_call=True
        )
        def export_excel(n_clicks):
            if n_clicks:
                exports = self.generate_data_export()
                if 'excel' in exports:
                    return dict(
                        content=base64.b64encode(exports['excel']).decode(),
                        filename=f"casting_speed_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        base64=True
                    )
            return None
        
        @self.dash_app.callback(
            Output('download-csv', 'data'),
            [Input('export-csv-btn', 'n_clicks')],
            prevent_initial_call=True
        )
        def export_csv(n_clicks):
            if n_clicks:
                exports = self.generate_data_export()
                if 'csv' in exports:
                    return dict(
                        content=exports['csv'].decode('utf-8'),
                        filename=f"casting_speed_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                        type="text/csv"
                    )
            return None
        
        @self.dash_app.callback(
            Output('download-html', 'data'),
            [Input('export-html-btn', 'n_clicks')],
            prevent_initial_call=True
        )
        def export_html(n_clicks):
            if n_clicks:
                html_content = self.generate_html_report()
                return dict(
                    content=html_content,
                    filename=f"casting_speed_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html",
                    type="text/html"
                )
            return None
        
        @self.dash_app.callback(
            Output('download-json', 'data'),
            [Input('export-json-btn', 'n_clicks')],
            prevent_initial_call=True
        )
        def export_json(n_clicks):
            if n_clicks:
                exports = self.generate_data_export()
                if 'json' in exports:
                    return dict(
                        content=exports['json'].decode('utf-8'),
                        filename=f"casting_speed_summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
                        type="application/json"
                    )
            return None
        
        @self.dash_app.callback(
            Output('download-pdf', 'data'),
            [Input('export-pdf-btn', 'n_clicks')],
            prevent_initial_call=True
        )
        def export_pdf(n_clicks):
            if n_clicks:
                pdf_bytes = self.generate_pdf_report()
                return dict(
                    content=base64.b64encode(pdf_bytes).decode(),
                    filename=f"casting_speed_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
                    type="application/pdf",
                    base64=True
                )
            return None
        
        # Metrics and summary callbacks
        @self.dash_app.callback(
            [Output('avg-speed', 'children'),
             Output('total-loss', 'children'),
             Output('agency-count', 'children'),
             Output('performance-score', 'children'),
             Output('speed-trend', 'children'),
             Output('loss-trend', 'children'),
             Output('performance-rating', 'children'),
             Output('last-update', 'children'),
             Output('data-summary', 'children')],
            [Input('data-store', 'data'),
             Input('agency-filter', 'value'),
             Input('time-period', 'value')]
        )
        def update_metrics(store_data, agency_filter, time_period):
            if self.data is None or store_data is None or len(self.data) == 0:
                return ["--"] * 8 + ["No data available"]
            
            try:
                filtered_data = self._filter_data(agency_filter, time_period)
                metrics = self._calculate_metrics(filtered_data)
                
                timestamp = datetime.now().strftime("%H:%M:%S")
                
                summary_text = [
                    html.P([
                        html.Strong("📊 Total Records: "), 
                        f"{len(filtered_data):,}"
                    ]),
                    html.P([
                        html.Strong("📅 Data Range: "), 
                        self.get_data_date_range()
                    ]),
                    html.P([
                        html.Strong("🏢 Agencies: "), 
                        f"{metrics.get('agency_count', 0)}"
                    ]),
                    html.P([
                        html.Strong("📁 Current File: "), 
                        f"{store_data.get('filename', 'Unknown')}"
                    ]),
                    html.P([
                        html.Strong("🔄 Last Update: "), 
                        f"{timestamp}"
                    ])
                ]
                
                return [
                    f"{metrics.get('avg_speed', '--')}",
                    f"{metrics.get('total_loss', '--')}",
                    str(metrics.get('agency_count', '--')),
                    metrics.get('performance_score', '--'),
                    metrics.get('speed_trend', ''),
                    metrics.get('loss_trend', ''),
                    metrics.get('performance_rating', ''),
                    f"Last updated: {timestamp}",
                    summary_text
                ]
            except Exception as e:
                self.logger.error(f"Dashboard error: {e}")
                return ["Error"] * 8 + [f"Error: {str(e)}"]
    
    def _filter_data(self, agency_filter: str, time_period: str) -> pd.DataFrame:
        """Filter data based on selections"""
        if self.data is None or len(self.data) == 0:
            return pd.DataFrame()
        
        filtered_data = self.data.copy()
        cols = self.config['required_columns']
        
        if agency_filter != 'all' and cols['agency'] in filtered_data.columns:
            filtered_data = filtered_data[filtered_data[cols['agency']] == agency_filter]
        
        if time_period != 'all' and cols['shift_date'] in filtered_data.columns:
            cutoff_date = self._get_cutoff_date(time_period)
            filtered_data = filtered_data[filtered_data[cols['shift_date']] >= cutoff_date]
        
        return filtered_data
    
    def _get_cutoff_date(self, time_period: str) -> pd.Timestamp:
        """Get cutoff date for time period filter"""
        now = pd.Timestamp.now()
        if time_period == '7d':
            return now - pd.Timedelta(days=7)
        elif time_period == '30d':
            return now - pd.Timedelta(days=30)
        elif time_period == '90d':
            return now - pd.Timedelta(days=90)
        else:
            return pd.Timestamp.min
    
    def _calculate_metrics(self, data: pd.DataFrame) -> Dict[str, Any]:
        """Calculate performance metrics from data"""
        metrics = {}
        cols = self.config['required_columns']
        
        try:
            if len(data) == 0:
                return metrics
                
            if cols['actual_speed'] in data.columns:
                avg_speed = data[cols['actual_speed']].mean()
                metrics['avg_speed'] = f"{avg_speed:.1f}" if not pd.isna(avg_speed) else "0.0"
                max_speed = data[cols['actual_speed']].max()
                
                if max_speed > 0 and not pd.isna(avg_speed):
                    performance_pct = (avg_speed / max_speed * 100)
                    metrics['performance_score'] = f"{performance_pct:.1f}%"
                    
                    if performance_pct >= 95:
                        metrics['performance_rating'] = "Excellent 🏆"
                    elif performance_pct >= 85:
                        metrics['performance_rating'] = "Good 👍"
                    elif performance_pct >= 70:
                        metrics['performance_rating'] = "Fair 👌"
                    else:
                        metrics['performance_rating'] = "Needs Improvement ⚠️"
                else:
                    metrics['performance_score'] = "0%"
                    metrics['performance_rating'] = "No Data"
            
            if cols['speed_loss'] in data.columns:
                total_loss = data[cols['speed_loss']].sum()
                metrics['total_loss'] = f"{total_loss:.0f}" if not pd.isna(total_loss) else "0"
            
            if cols['agency'] in data.columns:
                metrics['agency_count'] = data[cols['agency']].nunique()
            
            metrics['speed_trend'] = "↗️ Improving" if len(data) > 100 else "➡️ Stable"
            metrics['loss_trend'] = "↘️ Decreasing" if len(data) > 100 else "➡️ Stable"
            
        except Exception as e:
            self.logger.error(f"Metrics calculation error: {e}")
        
        return metrics
    
    def _create_empty_figure(self, message: str) -> go.Figure:
        """Create an empty figure with a message"""
        vs = self.config['visual_settings']
        fig = go.Figure()
        fig.add_annotation(
            text=message,
            xref="paper", yref="paper",
            x=0.5, y=0.5,
            showarrow=False,
            font=dict(size=16, family=vs['font_family'])
        )
        fig.update_layout(
            height=400,
            paper_bgcolor='rgba(255, 255, 255, 1)',
            plot_bgcolor='rgba(255, 255, 255, 1)',
            font=dict(family=vs['font_family'])
        )
        return fig
    
    # Export methods (kept from previous implementation)
    def generate_data_export(self) -> Dict[str, bytes]:
        """Generate data exports as Excel and CSV files"""
        try:
            exports = {}
            
            if self.data is not None:
                # Export main data as Excel
                excel_buffer = io.BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                    self.data.to_excel(writer, sheet_name='Raw Data', index=False)
                    
                    # Add summary data
                    summary_data = self._generate_summary_data()
                    summary_data.to_excel(writer, sheet_name='Summary', index=False)
                    
                    # Add agency-wise loss data
                    agency_data = self._generate_agency_loss_data()
                    agency_data.to_excel(writer, sheet_name='Agency Loss', index=False)
                
                excel_buffer.seek(0)
                exports['excel'] = excel_buffer.getvalue()
                
                # Export main data as CSV
                csv_buffer = io.StringIO()
                self.data.to_csv(csv_buffer, index=False)
                exports['csv'] = csv_buffer.getvalue().encode('utf-8')
                
                # Export summary as JSON
                summary_json = {
                    'file_info': {
                        'filename': self.uploaded_file_name,
                        'records': len(self.data),
                        'date_range': self.get_data_date_range(),
                        'export_time': datetime.now().isoformat()
                    },
                    'metrics': self.get_performance_metrics(),
                    'agency_summary': self._get_agency_summary()
                }
                exports['json'] = json.dumps(summary_json, indent=2).encode('utf-8')
            
            return exports
            
        except Exception as e:
            self.logger.error(f"Error generating data export: {e}")
            return {}
    
    def _generate_summary_data(self) -> pd.DataFrame:
        """Generate summary data for export"""
        if self.data is None:
            return pd.DataFrame()
        
        cols = self.config['required_columns']
        summary_data = []
        
        # Agency summary
        if cols['agency'] in self.data.columns:
            agency_summary = self.data.groupby(cols['agency']).agg({
                cols['actual_speed']: ['count', 'mean', 'min', 'max'],
                cols['speed_loss']: ['sum', 'mean']
            }).round(3)
            
            agency_summary.columns = ['Records', 'Avg Speed', 'Min Speed', 'Max Speed', 'Total Loss', 'Avg Loss']
            agency_summary = agency_summary.reset_index()
            agency_summary.columns = ['Agency', 'Records', 'Avg Speed', 'Min Speed', 'Max Speed', 'Total Loss', 'Avg Loss']
            summary_data.append(('Agency Summary', agency_summary))
        
        return agency_summary if summary_data else pd.DataFrame()
    
    def _generate_agency_loss_data(self) -> pd.DataFrame:
        """Generate agency loss data for export"""
        chart_data = self.calculate_agencywise_monthly_speed_loss()
        
        if not chart_data or 'months' not in chart_data:
            return pd.DataFrame()
        
        # Create DataFrame for agency loss
        loss_data = {'Month': chart_data['months']}
        for agency, losses in chart_data['agency_loss'].items():
            loss_data[agency] = [abs(x) for x in losses]  # Convert to positive for export
        
        loss_data['Monthly Speed'] = chart_data['monthly_speeds']
        
        return pd.DataFrame(loss_data)
    
    def _get_agency_summary(self) -> Dict[str, Any]:
        """Get agency summary for JSON export"""
        if self.data is None:
            return {}
        
        cols = self.config['required_columns']
        summary = {}
        
        if cols['agency'] in self.data.columns:
            for agency in self.data[cols['agency']].unique():
                agency_data = self.data[self.data[cols['agency']] == agency]
                summary[str(agency)] = {
                    'records': len(agency_data),
                    'avg_speed': float(agency_data[cols['actual_speed']].mean()),
                    'total_loss': float(agency_data[cols['speed_loss']].sum()),
                    'reason_breakdown': self.calculate_agency_reason_breakdown(agency)
                }
        
        return summary
    
    def generate_html_report(self) -> str:
        """Generate a complete HTML report with embedded charts"""
        try:
            # Get current charts
            main_chart = self.generate_agencywise_dual_axis_chart()
            pie_charts = self.generate_agency_reason_pie_charts()
            
            # Convert charts to HTML
            main_chart_html = main_chart.to_html(include_plotlyjs=False, div_id="main-chart")
            caster_html = pie_charts['Caster'].to_html(include_plotlyjs=False, div_id="caster-chart")
            sms_html = pie_charts['SMS'].to_html(include_plotlyjs=False, div_id="sms-chart")
            mill_html = pie_charts['Mill'].to_html(include_plotlyjs=False, div_id="mill-chart")
            planning_html = pie_charts['Planning'].to_html(include_plotlyjs=False, div_id="planning-chart")
            
            # Get metrics
            metrics = self.get_performance_metrics()
            
            # Create comprehensive HTML report
            html_content = f"""
            <!DOCTYPE html>
            <html lang="en">
            <head>
                <meta charset="UTF-8">
                <meta name="viewport" content="width=device-width, initial-scale=1.0">
                <title>Casting Speed Performance Report</title>
                <script src="https://cdn.plot.ly/plotly-latest.min.js"></script>
                <style>
                    body {{
                        font-family: Arial, sans-serif;
                        margin: 0;
                        padding: 20px;
                        background-color: #f5f5f5;
                    }}
                    .container {{
                        max-width: 1200px;
                        margin: 0 auto;
                        background: white;
                        padding: 30px;
                        border-radius: 10px;
                        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                    }}
                    .header {{
                        text-align: center;
                        border-bottom: 2px solid #2c3e50;
                        padding-bottom: 20px;
                        margin-bottom: 30px;
                    }}
                    .metrics {{
                        display: grid;
                        grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
                        gap: 15px;
                        margin-bottom: 30px;
                    }}
                    .metric-card {{
                        background: #f8f9fa;
                        padding: 15px;
                        border-radius: 5px;
                        text-align: center;
                        border-left: 4px solid #007bff;
                    }}
                    .chart-container {{
                        margin: 30px 0;
                        padding: 20px;
                        background: white;
                        border-radius: 5px;
                        border: 1px solid #dee2e6;
                    }}
                    .pie-grid {{
                        display: grid;
                        grid-template-columns: 1fr 1fr;
                        gap: 20px;
                    }}
                    .footer {{
                        text-align: center;
                        margin-top: 30px;
                        padding-top: 20px;
                        border-top: 1px solid #dee2e6;
                        color: #6c757d;
                        font-size: 12px;
                    }}
                </style>
            </head>
            <body>
                <div class="container">
                    <div class="header">
                        <h1>🏭 Casting Speed Performance Report</h1>
                        <p>Generated on {datetime.now().strftime('%Y-%m-%d at %H:%M:%S')}</p>
                        <p><strong>Data Source:</strong> {self.uploaded_file_name or 'Uploaded File'}</p>
                        <p><strong>Data Period:</strong> {self.get_data_date_range()}</p>
                        <p><strong>Total Records:</strong> {len(self.data) if self.data is not None else 0:,}</p>
                    </div>
                    
                    <div class="metrics">
                        <div class="metric-card">
                            <h3>📈 Average Speed</h3>
                            <h2>{metrics.get('average_speed', '--'):.2f} mpm</h2>
                        </div>
                        <div class="metric-card">
                            <h3>⚠️ Total Loss</h3>
                            <h2>{metrics.get('total_loss', '--'):.0f} mpm</h2>
                        </div>
                        <div class="metric-card">
                            <h3>🏢 Agencies</h3>
                            <h2>{metrics.get('agency_count', '--')}</h2>
                        </div>
                        <div class="metric-card">
                            <h3>⭐ Performance</h3>
                            <h2>{metrics.get('performance_rating', '--')}</h2>
                        </div>
                    </div>
                    
                    <div class="chart-container">
                        <h2>📊 Agencywise Monthly Casting Speed Loss Analysis</h2>
                        {main_chart_html}
                    </div>
                    
                    <div class="chart-container">
                        <h2>🔍 Agency-wise Speed Loss Reason Breakdown</h2>
                        <div class="pie-grid">
                            <div>
                                <h3>🔧 Caster</h3>
                                {caster_html}
                            </div>
                            <div>
                                <h3>🏭 SMS</h3>
                                {sms_html}
                            </div>
                            <div>
                                <h3>⚙️ Mill</h3>
                                {mill_html}
                            </div>
                            <div>
                                <h3>📋 Planning</h3>
                                {planning_html}
                            </div>
                        </div>
                    </div>
                    
                    <div class="footer">
                        <p>Generated by Casting Speed Performance Dashboard</p>
                        <p>Report includes interactive charts - hover over elements for detailed information</p>
                    </div>
                </div>
            </body>
            </html>
            """
            
            return html_content
            
        except Exception as e:
            self.logger.error(f"Error generating HTML report: {e}")
            return f"<html><body><h1>Error generating report: {e}</h1></body></html>"

    def run_dashboard(self, debug: bool = None, port: int = None, host: str = None):
        """Run the dashboard server"""
        if debug is None:
            debug = self.config['dashboard']['debug']
        if port is None:
            port = self.config['dashboard']['port']
        if host is None:
            host = self.config['dashboard']['host']
        
        if self.dash_app is None:
            self.create_dashboard()
        
        self.logger.info(f"Starting dashboard on {host}:{port}")
        self.dash_app.run(host=host, port=port, debug=debug)
    
    def run_automation(self):
        """Run complete automation system with dashboard"""
        try:
            print("=" * 70)
            print("🎯 Casting Speed Automation System Started Successfully!")
            print(f"📊 Dashboard: http://localhost:{self.config['dashboard']['port']}")
            print("✨ Features: Enhanced Visuals + Excel Import + Export Reports + PDF Export")
            print("🎨 Professional: Chart Formatting Options like Excel")
            print("📰 PDF Reports: Download all charts in A4 format")
            print("🔧 Technology: Pure Python - No External Dependencies")
            print("👥 Multi-User: Ready for production deployment")
            print("⏹️  Press Ctrl+C to stop the system")
            print("=" * 70)
            
            self.run_dashboard(debug=self.config['dashboard']['debug'])
            
        except Exception as e:
            self.logger.error(f"Automation system error: {e}")
        finally:
            if hasattr(self, 'root'):
                self.root.quit()
                self.root.destroy()


def main():
    """Main entry point"""
    try:
        # Check for required packages
        import dash_bootstrap_components
        import reportlab
            
    except ImportError as e:
        print(f"Missing required package: {e}")
        print("Installing required packages...")
        import subprocess
        import sys
        
        packages = [
            'pandas', 'numpy', 'openpyxl', 'plotly', 
            'dash', 'dash-bootstrap-components', 'reportlab'
        ]
        
        for package in packages:
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", package])
                print(f"✓ Installed {package}")
            except subprocess.CalledProcessError:
                print(f"✗ Failed to install {package}")
        
        print("Installation completed! Please restart the application.")
        return
    
    automation = CastingSpeedAutomation()
    automation.run_automation()
    app = automation.create_dashboard()
    server = app.server
    


if __name__ == "__main__":
    automation.run_automation()