"""Words whose hyphen is kept when a line ends at it: "custom-" and "-written" are parts of longer words with a hyphen.

The lists hold English words that stand before or after a hyphen much more often than inside a longer word.
"""

# before a hyphen: self-, two-, half-
FIRST = frozenset("""
activity adp akt animal antibiotic antibody antigen apoptosis attention autophagy bcl best beta bone bottom calcium
cancer charge chemotherapy chip cholesterol chromatin cisplatin closed cocaine community concentration cost crispr
culture cycle decision depression diabetes diffusion disease dna donor dose double drug dual early ebv edta eighty
energy enzyme epithelial evidence exercise family fda fifty finite first fitc five fixed fluorescence formalin forty
freeze frequency full gender genome gfp glucose goal gram growth half hands hcv hdl hiv homology hormone hpv hrp
hypoxia immune infection inflammation insulin intensity interferon ipsc iron laboratory laser ligand likert liquid
loss lps matrix medium membrane methicillin microtubule middle mirna mitochondria mixed mock moderate molecular
monocyte muscle negative neuron neutrophil nf nucleotide nutrient obesity opioid paired patient pcr peer penicillin
peptide performance peroxidase phase phosphate platelet platinum population positive pregnancy pressure promoter
quality quasi radiation rate receptor redox replication resistance resource reverse risk rna rnase rt salt same sars
sds self sequence serum seventy single sirna sixty size solvent strain streptavidin structure substrate surface task
temperature theory third thirty three tissue trade treatment triple tris twenty two ultrasound user uv vaccine vector
virus voltage voxel well zero zinc
""".split())

# after a hyphen: -based, -free, -induced
LAST = frozenset("""
acetyl actin adapted administered administration affinity akt alpha amplitude analyses analysis aortic approved
assisted associated attenuated averaged based bearing beta binding biotin bonding bottom buffered built cadherin
catalyzed causing cell cells centered centred chain choice cholesterol clamp coa coated confidence conjugated
conserved containing contrast coupled cov covid deficient degrading degree density derived designed developed
dimensional directed distance doped dried driven effect effects encoded energy enhanced established ethnic exercise
fat five focused four free frequency friendly frozen gamma gfp glo glucose grained growing guided handed hcl healing
helix histone hospital human income incubation independent induced inducible inducing infiltrating inflammatory
informed injury intensity intensive intervention learning ligand limiting linked lived living lowering lymphocyte
lysine made making management matched maze mediated mesenchymal mirna mode moderate modifying month mrna myc negative
noise occurring onset organ oriented pandemic pcr peak performance photon polyacrylamide poor positive prepared
pressure producing promoting prone purified quality quantitative random reactive recorded reducing regression reported
resistant resolution response review risk saving seeking seven shaped shifting sided six smoker smokers speaking
specific spectrum squared stimulating strand stranded subject subjects tagged targeted targeting tau temperature term
terminal terminus threatening three tissue transcriptional transfected transformed transplant tubulin tumorigenic
tuned two vaccination validated value values volume walled years
""".split())
