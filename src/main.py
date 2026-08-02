import streamlit as st
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import os

# -------------------------------------------------------------
# Configuration and Styling
# -------------------------------------------------------------
st.set_page_config(
    page_title="Simple Data Analytics Dashboard",
    page_icon="📊",
    layout="wide"
)

# Custom Style for clean look
st.markdown("""
<style>
    h1, h2, h3 {
        color: #1e293b;
        font-family: 'Inter', sans-serif;
    }
    .excel-box {
        background-color: #f0fdf4;
        border: 1px solid #bbf7d0;
        border-radius: 8px;
        padding: 15px;
        margin-top: 10px;
        color: #166534;
        font-size: 13px;
    }
    .excel-header {
        font-weight: bold;
        display: flex;
        align-items: center;
        margin-bottom: 5px;
    }
</style>
""", unsafe_allow_html=True)

# Helper Paths
base_dir = "/Users/mac/Documents/Tech_projects/codveda_internship"
datasets_dir = os.path.join(base_dir, "Data Set For Task")

# Load Datasets
@st.cache_data
def load_stock_data():
    return pd.read_csv(os.path.join(base_dir, "cleaned_stock_prices.csv"))

@st.cache_data
def load_housing_data():
    columns = ['CRIM', 'ZN', 'INDUS', 'CHAS', 'NOX', 'RM', 'AGE', 'DIS', 'RAD', 'TAX', 'PTRATIO', 'B', 'LSTAT', 'MEDV']
    return pd.read_csv(os.path.join(datasets_dir, "4) house Prediction Data Set.csv"), sep=r'\s+', header=None, names=columns)

@st.cache_data
def load_sentiment_data():
    return pd.read_csv(os.path.join(base_dir, "preprocessed_sentiment.csv"))

# -------------------------------------------------------------
# Dashboard Layout
# -------------------------------------------------------------
st.title("📊 Simple Excel-Replicable Analytics Dashboard")
st.markdown("""
This simple dashboard presents **4 key charts** from the internship datasets. 
Each visualization is designed to be easily replicated using standard operations in **Microsoft Excel**.
""")

# Load data
df_stock = load_stock_data()
df_housing = load_housing_data()
df_sentiment = load_sentiment_data()

# Grid: 2 rows of 2 columns
col1, col2 = st.columns(2)

# --- CHART 1: AAPL Stock Price Trend (Line Chart) ---
with col1:
    st.subheader("1. AAPL Stock Price Trend")
    aapl_df = df_stock[df_stock['symbol'] == 'AAPL'].sort_values('date')
    
    fig, ax = plt.subplots(figsize=(8, 4.5))
    ax.plot(pd.to_datetime(aapl_df['date']), aapl_df['close'], color='#10b981', linewidth=2)
    ax.set_title("AAPL Closing Price (2014 - 2017)", fontsize=11, fontweight='bold')
    ax.set_xlabel("Date", fontsize=9)
    ax.set_ylabel("Closing Price ($)", fontsize=9)
    ax.grid(True, linestyle='--', alpha=0.3)
    plt.tight_layout()
    st.pyplot(fig)
    
    # Excel replication box
    st.markdown("""
    <div class="excel-box">
        <div class="excel-header">📈 How to Replicate in Excel:</div>
        1. Open <b>cleaned_stock_prices.csv</b>.<br>
        2. Filter the <b>symbol</b> column for <b>AAPL</b>.<br>
        3. Select the <b>date</b> and <b>close</b> columns.<br>
        4. Click <b>Insert</b> → <b>Line Chart</b> (2D Line).
    </div>
    """, unsafe_allow_html=True)

# --- CHART 2: Top 5 Stocks by Average Daily Volume (Bar Chart) ---
with col2:
    st.subheader("2. Top 5 Stocks by Average Trading Volume")
    avg_volume = df_stock.groupby('symbol')['volume'].mean().reset_index()
    top_5_volume = avg_volume.sort_values('volume', ascending=False).head(5)
    
    fig, ax = plt.subplots(figsize=(8, 4.5))
    sns.barplot(data=top_5_volume, x='symbol', y='volume', palette='Greens_d', ax=ax)
    ax.set_title("Top 5 Stocks by Avg Volume", fontsize=11, fontweight='bold')
    ax.set_xlabel("Stock Symbol", fontsize=9)
    ax.set_ylabel("Avg Volume (in millions)", fontsize=9)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x*1e-6:.0f}M'))
    plt.tight_layout()
    st.pyplot(fig)
    
    # Excel replication box
    st.markdown("""
    <div class="excel-box">
        <div class="excel-header">📊 How to Replicate in Excel:</div>
        1. Select all data in <b>cleaned_stock_prices.csv</b>.<br>
        2. Click <b>Insert</b> → <b>PivotTable</b>.<br>
        3. Drag <b>symbol</b> to Rows, and <b>volume</b> to Values (set to Summarize by <b>Average</b>).<br>
        4. Sort descending by volume, keep the top 5, and insert a <b>Clustered Column Chart</b>.
    </div>
    """, unsafe_allow_html=True)

st.write("---")

col3, col4 = st.columns(2)

# --- CHART 3: Housing Prices vs. Rooms with Trendline (Scatter Plot) ---
with col3:
    st.subheader("3. House Prices (MEDV) vs. Number of Rooms (RM)")
    
    fig, ax = plt.subplots(figsize=(8, 4.5))
    ax.scatter(df_housing['RM'], df_housing['MEDV'], color='#3b82f6', alpha=0.5, edgecolors='none')
    
    # Plot Trendline
    m, b = np.polyfit(df_housing['RM'], df_housing['MEDV'], 1)
    x_range = np.linspace(df_housing['RM'].min(), df_housing['RM'].max(), 100)
    ax.plot(x_range, m*x_range + b, color='#ef4444', linewidth=2.5, label=f'y = {m:.2f}x + {b:.2f}')
    
    ax.set_title("Boston Housing: RM vs. MEDV", fontsize=11, fontweight='bold')
    ax.set_xlabel("Average Rooms (RM)", fontsize=9)
    ax.set_ylabel("Median House Price ($1000s)", fontsize=9)
    ax.legend()
    plt.tight_layout()
    st.pyplot(fig)
    
    # Excel replication box
    st.markdown("""
    <div class="excel-box">
        <div class="excel-header">📉 How to Replicate in Excel:</div>
        1. Open <b>house Prediction Data Set.csv</b> using whitespace separator.<br>
        2. Select the <b>RM</b> (rooms) and <b>MEDV</b> (price) columns.<br>
        3. Click <b>Insert</b> → <b>Scatter Plot</b>.<br>
        4. Right-click a data point on the chart, click <b>Add Trendline</b>, and check <b>Display Equation on Chart</b>.<br>
        5. Formula equivalents: <code>=SLOPE(MEDV_range, RM_range)</code> and <code>=INTERCEPT(MEDV_range, RM_range)</code>.
    </div>
    """, unsafe_allow_html=True)

# --- CHART 4: Sentiment Distribution (Column Chart) ---
with col4:
    st.subheader("4. NLP Text Sentiment Distribution")
    sent_counts = df_sentiment['calculated_sentiment'].value_counts().reindex(['Positive', 'Neutral', 'Negative'])
    
    fig, ax = plt.subplots(figsize=(8, 4.5))
    sns.barplot(x=sent_counts.index, y=sent_counts.values, palette=['#10b981', '#64748b', '#ef4444'], ax=ax)
    ax.set_title("Sentiment Counts", fontsize=11, fontweight='bold')
    ax.set_xlabel("Sentiment Category", fontsize=9)
    ax.set_ylabel("Count", fontsize=9)
    plt.tight_layout()
    st.pyplot(fig)
    
    # Excel replication box
    st.markdown("""
    <div class="excel-box">
        <div class="excel-header">📊 How to Replicate in Excel:</div>
        1. Open <b>preprocessed_sentiment.csv</b>.<br>
        2. In a new column, use COUNTIF formulas to get counts:<br>
           <code>=COUNTIF(C:C, "Positive")</code><br>
           <code>=COUNTIF(C:C, "Neutral")</code><br>
           <code>=COUNTIF(C:C, "Negative")</code><br>
        3. Select the counts and insert a <b>Clustered Column Chart</b>.
    </div>
    """, unsafe_allow_html=True)
