#!/usr/bin/env python3
import os
import json
import time
import glob
import pandas as pd
import shutil
import logging
import tempfile
import random
import io
from openpyxl.chart import BarChart, Reference
from flask import Flask, request, jsonify, Response, send_file, session
from flask_cors import CORS
from werkzeug.utils import secure_filename

# QIIME 2 imports
try:
    import qiime2
    from qiime2.plugins import dada2, feature_classifier, demux, metadata, taxa, diversity
    # New QIIME2 versions (2024.10+) need threading initialization in Flask threads
    import threading
    from qiime2.sdk.parallel_config import PARALLEL_CONFIG
except Exception as e:
    print(f"Error: QIIME 2 or its plugins not found. Details: {e}")

app = Flask(__name__)
app.secret_key = 'quantum_16s_secret_key' # For session captcha
CORS(app)

# Global lock to prevent simultaneous heavy QIIME2 runs
PIPELINE_LOCK = threading.Lock()

# --- Configuration ---
BASE_WORKING_DIR = os.path.join(os.getcwd(), 'workdir')
BASE_UPLOAD_FOLDER = os.path.join(os.getcwd(), 'uploads')
os.makedirs(BASE_WORKING_DIR, exist_ok=True)
os.makedirs(BASE_UPLOAD_FOLDER, exist_ok=True)

def get_client_id():
    cid = request.headers.get('X-Client-ID')
    if not cid:
        cid = request.args.get('client_id')
    if not cid:
        cid = 'default'
    return secure_filename(cid)

def get_working_dir():
    path = os.path.join(BASE_WORKING_DIR, get_client_id())
    os.makedirs(path, exist_ok=True)
    return path

def get_upload_dir():
    path = os.path.join(BASE_UPLOAD_FOLDER, get_client_id())
    os.makedirs(path, exist_ok=True)
    return path

# Default reference artifacts (assumed to be in current dir)
REF_SEQS = 'silva-138-99-seqs-515-806.qza'
REF_TAX  = 'silva-138-99-tax-515-806.qza'

# --- Helpers ---

def init_q2_thread():
    """Ensure QIIME2 parallel context is initialized in this thread."""
    if not hasattr(PARALLEL_CONFIG, 'action_executor_mapping'):
        PARALLEL_CONFIG.dfk = None
        PARALLEL_CONFIG.parallel_config = None
        PARALLEL_CONFIG.action_executor_mapping = {}

def create_manifest(folder_path):
    """Scan folder for FASTQ files and create a manifest dataframe."""
    fastq_files = []
    # Check for gz and non-gz
    for ext in ['*.fastq', '*.fq', '*.fastq.gz', '*.fq.gz']:
        fastq_files.extend(glob.glob(os.path.join(folder_path, ext)))
    
    if not fastq_files:
        return None

    entries = []
    # Try to detect paired-end by common suffixes
    # A simple way is to group by prefix before _R1 or _R2
    for fpath in sorted(fastq_files):
        fname = os.path.basename(fpath)
        # Sample ID heuristic: everything before the first underscore or dot
        sample_id = fname.split('_')[0].split('.')[0]
        
        direction = 'forward'
        if '_R2' in fname or '.R2' in fname or '_2.fastq' in fname:
            direction = 'reverse'
        
        entries.append({
            'sample-id': sample_id,
            'absolute-filepath': os.path.abspath(fpath),
            'direction': direction
        })
    
    df = pd.DataFrame(entries)
    return df

# Replaced UPLOAD_FOLDER with get_upload_dir() above

# --- Production Helpers ---

@app.route('/get-captcha', methods=['GET'])
def get_captcha():
    """Simple math captcha for bot protection."""
    n1 = random.randint(1, 10)
    n2 = random.randint(1, 10)
    session['captcha_answer'] = n1 + n2
    return jsonify({
        'question': f"What is {n1} + {n2}?",
        'status': 'ok'
    })

@app.route('/upload-chunk', methods=['POST'])
def upload_chunk():
    """Handle FASTQ file uploads from the public portal in chunks."""
    file = request.files.get('file')
    filename = request.form.get('filename')
    chunk_index = int(request.form.get('chunkIndex', 0))
    
    if not file or not filename:
        return jsonify({'error': 'Missing file or filename'}), 400
        
    filename = secure_filename(filename)
    upload_dir = get_upload_dir()
    
    chunk_filename = f"{filename}.part{chunk_index}"
    chunk_path = os.path.join(upload_dir, chunk_filename)
    
    try:
        with open(chunk_path, 'wb') as f:
            f.write(file.read())
        return jsonify({'status': 'ok', 'chunkIndex': chunk_index})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/merge-chunks', methods=['POST'])
def merge_chunks():
    """Merge all uploaded .part files securely into the final FASTQ file."""
    data = request.get_json()
    filename = secure_filename(data.get('filename'))
    total_chunks = int(data.get('totalChunks', 0))
    upload_dir = get_upload_dir()
    
    final_path = os.path.join(upload_dir, filename)
    
    try:
        with open(final_path, 'wb') as outfile:
            for i in range(total_chunks):
                part_path = os.path.join(upload_dir, f"{filename}.part{i}")
                with open(part_path, 'rb') as infile:
                    outfile.write(infile.read())
                os.remove(part_path) # Clean up pieces instantly
        return jsonify({'status': 'ok', 'filename': filename})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/get-uploads', methods=['GET'])
def get_uploads():
    """Return a list of files already uploaded by this client."""
    upload_dir = get_upload_dir()
    files = []
    if os.path.exists(upload_dir):
        files = [f for f in os.listdir(upload_dir) if f.endswith(('.fastq', '.fastq.gz', '.fq', '.fq.gz'))]
    return jsonify({'files': files})

@app.route('/clear-workspace', methods=['POST'])
def clear_workspace():
    """Delete all files in the current client's isolated sandbox."""
    try:
        upload_dir = get_upload_dir()
        if os.path.exists(upload_dir):
            for filename in os.listdir(upload_dir):
                file_path = os.path.join(upload_dir, filename)
                if os.path.isfile(file_path):
                    os.remove(file_path)
        return jsonify({'status': 'ok'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/export-excel', methods=['GET'])
def export_excel():
    """Export results as a cleanly formatted and charted Taxonomic Excel report."""
    try:
        working_dir = get_working_dir()
        table_path = os.path.join(working_dir, 'table.qza')
        tax_path = os.path.join(working_dir, 'taxonomy.qza')
        stats_path = os.path.join(working_dir, 'stats.qza')
        
        if not all(os.path.exists(p) for p in [table_path, tax_path, stats_path]):
            return jsonify({'error': 'Results not found.'}), 404
            
        # Load artifacts
        table_df = qiime2.Artifact.load(table_path).view(pd.DataFrame)
        tax_df = qiime2.Artifact.load(tax_path).view(pd.DataFrame)
        stats_df = qiime2.Artifact.load(stats_path).view(qiime2.Metadata).to_dataframe()
        
        # Parse Taxon strings into individual rank columns
        ranks = ['Domain', 'Phylum', 'Class', 'Order', 'Family', 'Genus', 'Species']
        if 'Taxon' in tax_df.columns:
            def parse_taxon_string(t_str):
                parts = [p.strip() for p in str(t_str).split(';')]
                res = {}
                for p in parts:
                    if '__' in p:
                        lvl, name = p.split('__', 1)
                        if lvl == 'd': res['Domain'] = name
                        elif lvl == 'p': res['Phylum'] = name
                        elif lvl == 'c': res['Class'] = name
                        elif lvl == 'o': res['Order'] = name
                        elif lvl == 'f': res['Family'] = name
                        elif lvl == 'g': res['Genus'] = name
                        elif lvl == 's': res['Species'] = name
                return pd.Series(res)
                
            parsed_tax = tax_df['Taxon'].apply(parse_taxon_string)
            for r in ranks:
                if r not in parsed_tax.columns:
                    parsed_tax[r] = 'Unclassified'
            parsed_tax = parsed_tax[ranks].fillna('Unclassified')
            tax_df = tax_df.join(parsed_tax)
            
        # --- Create Taxonomic Abundance Matrices ---
        # table_df index varies depending on pipeline output. Usually index=sample, columns=ASVs.
        # Transpose so ASVs are rows and Samples are columns.
        abundance_df = table_df.T 
        
        # Join with taxonomy to give ASVs their string labels
        combined = abundance_df.join(tax_df)
        
        # Groupings
        # Identify sample columns (the ones that exist in abundance_df)
        sample_cols = abundance_df.columns.tolist()
        
        def group_and_format(level):
            grouped = combined.groupby(level, dropna=False)[sample_cols].sum()
            # Sort by total abundance across all samples securely
            grouped['Total'] = grouped.sum(axis=1)
            grouped = grouped.sort_values(by='Total', ascending=False).drop(columns=['Total'])
            return grouped

        family_grouped = group_and_format('Family')
        genus_grouped = group_and_format('Genus')
        phylum_grouped = group_and_format('Phylum')
        
        # Create an Excel writer
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            # Write matrices
            family_grouped.to_excel(writer, sheet_name='Family_Abundance')
            genus_grouped.to_excel(writer, sheet_name='Genus_Abundance')
            phylum_grouped.to_excel(writer, sheet_name='Phylum_Abundance')
            
            # Write Denoising stats
            stats_df.to_excel(writer, sheet_name='Denoising_Stats')
            
            # Access the workbook to insert charts
            workbook  = writer.book
            
            # Function to inject Stacked Bar Charts
            def inject_chart(sheet_name, dataframe):
                worksheet = workbook[sheet_name]
                chart = BarChart()
                chart.type = "col"
                chart.style = 10
                chart.title = f"{sheet_name.split('_')[0]} Distribution Composition"
                chart.y_axis.title = 'Reads'
                chart.x_axis.title = 'Samples'
                chart.grouping = "stacked"
                chart.overlap = 100
                
                # Excel row/col references are 1-based. 
                # dataframe index (taxa names) is in col 1. Samples start in col 2.
                data = Reference(worksheet, min_col=2, min_row=1, max_col=dataframe.shape[1]+1, max_row=dataframe.shape[0]+1)
                cats = Reference(worksheet, min_col=1, min_row=2, max_row=dataframe.shape[0]+1)
                
                # We need data arranged as series per taxon. Openpyxl prefers series in columns if from_rows=False. 
                # Since columns are samples, adding data(from_rows=True) creates a series for each row (Taxon).
                chart.add_data(data, titles_from_data=False, from_rows=True) 
                
                # The categories (X axis) are now the samples. Wait, if from_rows=True, categories are the columns headers.
                cats_samples = Reference(worksheet, min_col=2, min_row=1, max_col=dataframe.shape[1]+1)
                chart.set_categories(cats_samples)
                
                # Set series titles manually based on the Taxon rows
                for idx, row in enumerate(dataframe.index):
                    if idx < len(chart.series):
                        chart.series[idx].title = str(row)
                
                # Place chart to the right of the data
                worksheet.add_chart(chart, f"{chr(65 + min(20, dataframe.shape[1]+2))}2")

            # Inject charts for top 20 items to prevent crashing Excel graphic engine
            inject_chart('Family_Abundance', family_grouped.head(15))
            inject_chart('Phylum_Abundance', phylum_grouped.head(15))
            
        output.seek(0)
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='16S_Quantum_Taxonomy_Report.xlsx'
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

def calculate_q30(fastq_path, max_records=10000):
    """Calculate % of bases with Q >= 30 from a FASTQ file."""
    import gzip
    q30_bases = 0
    total_bases = 0
    try:
        opener = gzip.open if fastq_path.endswith('.gz') else open
        with opener(fastq_path, 'rt') as f:
            count = 0
            for i, line in enumerate(f):
                if i % 4 == 3: # Quality line
                    qual_str = line.strip()
                    for char in qual_str:
                        # Phred+33: Q = ord(char) - 33
                        if ord(char) - 33 >= 30:
                            q30_bases += 1
                        total_bases += 1
                    count += 1
                    if count >= max_records:
                        break
        return (q30_bases / total_bases * 100) if total_bases > 0 else 0
    except:
        return 0

@app.route('/get-quality-stats', methods=['GET'])
def get_quality_stats():
    """Sample FASTQ files to estimate Q30 quality."""
    path = request.args.get('path')
    if not path or not os.path.exists(path):
        return jsonify({'error': 'Path not found'}), 400
        
    fastqs = [f for f in os.listdir(path) if f.endswith(('.fastq', '.fastq.gz', '.fq', '.fq.gz'))]
    if not fastqs:
        return jsonify({'q30': 0})
        
    # Sample up to 3 random files
    import random
    sample_size = min(3, len(fastqs))
    selected = random.sample(fastqs, sample_size)
    
    results = []
    for f in selected:
        results.append(calculate_q30(os.path.join(path, f)))
        
    avg_q30 = sum(results) / len(results) if results else 0
    return jsonify({'q30': round(avg_q30, 1)})

@app.route('/ping')
def ping():
    return jsonify({
        'status': 'ok',
        'qiime2_version': qiime2.__version__,
        'working_dir': BASE_WORKING_DIR,
        'ref_seqs': os.path.exists(REF_SEQS),
        'ref_tax': os.path.exists(REF_TAX)
    })

@app.route('/auto-manifest', methods=['POST'])
def auto_manifest():
    data = request.json
    folder_path = data.get('path')
    if folder_path == 'uploads':
        folder_path = get_upload_dir()
        
    if not folder_path or not os.path.exists(folder_path):
        return jsonify({'error': f'Invalid or missing path: {folder_path}'}), 400
    
    df = create_manifest(folder_path)
    if df is None:
        return jsonify({'error': 'No FASTQ files found in directory.'}), 404
    
    # Check if it's paired or single based on directions found
    has_reverse = any(df['direction'] == 'reverse')
    
    working_dir = get_working_dir()
    manifest_path = os.path.join(working_dir, 'manifest.tsv')
    df.to_csv(manifest_path, sep='\t', index=False)
    
    return jsonify({
        'status': 'ok',
        'manifest_path': manifest_path,
        'samples': df['sample-id'].nunique(),
        'files': len(df),
        'is_paired': has_reverse,
        'preview': df.head(5).to_dict(orient='records')
    })

@app.route('/run-pipeline', methods=['POST'])
def run_pipeline():
    """Execute the full QIIME2 pipeline with global lock."""
    if PIPELINE_LOCK.locked():
        return jsonify({'error': 'Server Busy: Another pipeline is currently running. Please try again in a few minutes.'}), 503

    init_q2_thread()
    data = request.get_json()
    
    # Captcha Validation
    user_answer = data.get('captcha_answer')
    if not user_answer or int(user_answer) != session.get('captcha_answer'):
        return jsonify({'error': 'Invalid Captcha answer.'}), 403
        
    manifest_path = data.get('manifest_path')
    is_paired = data.get('is_paired', True)
    
    if not manifest_path or not os.path.exists(manifest_path):
        return jsonify({'error': 'Manifest not found. Run /auto-manifest first.'}), 400

    working_dir = get_working_dir()
    log_filename = os.path.join(working_dir, 'pipeline.log')
    if os.path.exists(log_filename):
        os.remove(log_filename)

    def log_q2(msg, filename):
        with open(filename, 'a') as f:
            f.write(f"[{time.strftime('%H:%M:%S')}] {msg}\n")

    try:
        with PIPELINE_LOCK:
            # 1. Import
            log_q2("Importing FASTQ data...", log_filename)
            input_format = 'PairedEndFastqManifestPhred33V2' if is_paired else 'SingleEndFastqManifestPhred33V2'
            semantic_type = 'SampleData[PairedEndSequencesWithQuality]' if is_paired else 'SampleData[SequencesWithQuality]'
            
            imported_data = qiime2.Artifact.import_data(
                semantic_type,
                manifest_path,
                view_type=input_format
            )
            imported_data.save(os.path.join(working_dir, 'demux.qza'))

            # 2. DADA2
            log_q2("Running DADA2 denoising...", log_filename)
            if is_paired:
                denoise_results = dada2.actions.denoise_paired(
                    demultiplexed_seqs=imported_data,
                    trunc_len_f=0, 
                    trunc_len_r=0,
                    n_threads=0
                )
            else:
                denoise_results = dada2.actions.denoise_single(
                    demultiplexed_seqs=imported_data,
                    trunc_len=0,
                    n_threads=0
                )
            
            denoise_results.table.save(os.path.join(working_dir, 'table.qza'))
            denoise_results.representative_sequences.save(os.path.join(working_dir, 'rep-seqs.qza'))
            denoise_results.denoising_stats.save(os.path.join(working_dir, 'stats.qza'))

            # 3. Taxonomy
            log_q2("Classifying taxonomy...", log_filename)
            if not os.path.exists(REF_SEQS) or not os.path.exists(REF_TAX):
                return jsonify({'error': 'Reference database not found.'}), 500
                
            ref_seqs_art = qiime2.Artifact.load(REF_SEQS)
            ref_tax_art = qiime2.Artifact.load(REF_TAX)
            
            classification_results = feature_classifier.actions.classify_consensus_vsearch(
                query=denoise_results.representative_sequences,
                reference_reads=ref_seqs_art,
                reference_taxonomy=ref_tax_art,
                threads=0
            )
            classification_results.classification.save(os.path.join(working_dir, 'taxonomy.qza'))
            
            # 4. Diversity Metrics
            log_q2("Calculating Alpha Diversity (Shannon)...", log_filename)
            alpha_results = diversity.actions.alpha(
                table=denoise_results.table,
                metric='shannon'
            )
            alpha_results.alpha_diversity.save(os.path.join(working_dir, 'shannon.qza'))
            
            log_q2("Pipeline complete!", log_filename)
            return jsonify({'status': 'complete'})
            
    except Exception as e:
        import traceback
        traceback.print_exc()
        log_q2(f"PIPELINE CRASH: {str(e)}", log_filename)
        return jsonify({'error': f"Pipeline failed: {str(e)}"}), 500

@app.route('/get-alpha-diversity', methods=['GET'])
def get_alpha_diversity():
    """Extract Shannon Diversity index per sample."""
    init_q2_thread()
    try:
        working_dir = get_working_dir()
        shannon_path = os.path.join(working_dir, 'shannon.qza')
        if not os.path.exists(shannon_path):
            return jsonify({'error': 'Shannon index not found.'}), 404
            
        shannon_art = qiime2.Artifact.load(shannon_path)
        shannon_df = shannon_art.view(pd.Series).to_frame(name='Shannon')
        shannon_df.index.name = 'Sample'
        
        return jsonify(shannon_df.reset_index().to_dict(orient='records'))
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/get-taxonomy-data', methods=['GET'])
def get_taxonomy_data():
    """Extract long-form taxonomy data for Plotly using vectorized Pandas operations."""
    init_q2_thread()
    try:
        working_dir = get_working_dir()
        table_path = os.path.join(working_dir, 'table.qza')
        tax_path = os.path.join(working_dir, 'taxonomy.qza')
        
        if not os.path.exists(table_path) or not os.path.exists(tax_path):
            return jsonify({'error': 'Results not found. Run pipeline first.'}), 404
            
        table_art = qiime2.Artifact.load(table_path)
        tax_art = qiime2.Artifact.load(tax_path)
        
        table_df = table_art.view(pd.DataFrame)
        tax_df = tax_art.view(pd.DataFrame)
        
        # 1. Melt the table to long-form (Samples x Features)
        melted = table_df.reset_index().melt(id_vars='index', var_name='FeatureID', value_name='Abundance')
        melted.columns = ['Sample', 'FeatureID', 'Abundance']
        
        # 2. Filter out zero abundance to keep JSON small
        melted = melted[melted['Abundance'] > 0]
        
        # 3. Merge with taxonomy
        merged = melted.merge(tax_df[['Taxon']], left_on='FeatureID', right_index=True)
        
        # 4. Convert back to list of dicts for JSON
        # This is significantly faster than the nested loop
        return jsonify(merged[['Sample', 'Taxon', 'Abundance']].to_dict(orient='records'))
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/get-stats', methods=['GET'])
def get_stats():
    """Extract denoising stats for the UI."""
    init_q2_thread()
    try:
        working_dir = get_working_dir()
        stats_path = os.path.join(working_dir, 'stats.qza')
        if not os.path.exists(stats_path):
            return jsonify({'error': 'Stats not found.'}), 404
            
        stats_art = qiime2.Artifact.load(stats_path)
        # DenoisingStats needs to be viewed as Metadata to safely convert to DF
        stats_df = stats_art.view(qiime2.Metadata).to_dataframe()
        return jsonify(stats_df.to_dict(orient='index'))
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/')
def serve_index():
    response = send_file('index.html')
    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    return response

@app.route('/download-utility')
def download_utility():
    """Serves the fastq downsampling python script."""
    return send_file('downsample_fastq.py', as_attachment=True, download_name='downsample_fastq.py')

@app.after_request
def add_header(response):
    """Prevent Cloudflare/proxies from caching sensitive workspace APIs."""
    if 'Cache-Control' not in response.headers:
        response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '-1'
    return response

if __name__ == '__main__':
    # Threaded=True is now safe with our init_q2_thread() fixes
    # To use SSL for testing: app.run(..., ssl_context='adhoc')
    use_ssl = os.environ.get('USE_SSL', 'false').lower() == 'true'
    app.run(
        host='0.0.0.0', 
        port=5000, 
        debug=True, 
        threaded=True,
        ssl_context='adhoc' if use_ssl else None
    )
