# 16S-Quantum
16S QUANTUM is a web-based platform for streamlined 16S microbiome analysis, converting raw FASTQ files into taxonomic profiles, alpha diversity metrics, and publication-ready reports using QIIME2 and DADA2. It combines an intuitive interface with scalable local deployment options.


16S QUANTUM

16S QUANTUM is a high-performance web-based platform for streamlined 16S rRNA microbiome analysis, transforming raw FASTQ files into taxonomic profiles, alpha diversity metrics, and publication-ready reports using QIIME2 and DADA2.

Designed for both accessibility and scalability, the platform removes the need for complex command-line workflows and allows researchers to perform end-to-end microbiome analysis through an intuitive web interface.

Features
FASTQ upload and automated preprocessing
DADA2-based denoising and ASV generation
QIIME2 taxonomic classification using the SILVA database
Relative abundance analysis
Alpha diversity metrics (including Shannon diversity)
Publication-ready barplots and summary visualizations
Native Excel (.xlsx) report generation with embedded charts
Multi-sample support (96+ samples)
Hybrid cloud/local deployment for large datasets
Python downsampling utility for terabyte-scale cohorts
Why 16S QUANTUM?

Microbiome analysis often requires extensive command-line expertise, Linux environments, and significant manual post-processing before results become publication-ready.

16S QUANTUM bridges this gap by providing:

zero-configuration analysis
reproducible standardized workflows
direct publication-ready outputs
scalable infrastructure for both small and large cohorts

The goal is simple: reduce the time from sequencing to biological insight.

Architecture

The platform combines:

Frontend
Modern web interface for FASTQ upload and project management
Real-time progress monitoring
Interactive visualization of taxonomic abundance and diversity metrics
Backend
QIIME2 workflow integration
DADA2 denoising engine
SILVA-based taxonomy assignment
Automated report generation
Reservoir sampling utility for memory-efficient handling of large FASTQ files

Local Deployment

For very large cohorts or restricted institutional environments, users can run the platform locally using the same interface and identical analytical workflow.

This avoids:

large internet uploads
server-side storage limitations
institutional data-sharing restrictions
Installation
Requirements
Linux server (recommended)
Python 3.10+
QIIME2
DADA2 dependencies
R (for downstream reporting modules)
sufficient storage for FASTQ processing
