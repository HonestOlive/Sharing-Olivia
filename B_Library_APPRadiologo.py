
#Data library

Val_Tip_Pac = ["CITADO","URGENCIAS","INTERPRETACION"]

Libreria_Estudios = {
    "ULTRASONIDO": {
        "ABDOMINAL": ["NORMAL","ADENITIS_MESENTERICA","ESTEATOSIS","NEFROPATIA_CRONICA"],
        "CUELLO": ["NORMAL"],
        "DOPPLER_ABDOMINAL": ["NORMAL"],
        "DOPPLER_ARTERIAL": ["NORMAL"],
        "DOPPLER_CAROTIDEO": ["NORMAL"],
        "DOPPLER_EXTREMIDAD": ["NORMAL"],
        "DOPPLER_HEPATICO": ["NORMAL"],
        "DOPPLER_RENAL_BILATERAL": ["NORMAL"],
        "DOPPLER_RENAL_TRANSPLANTE": ["NORMAL"],
        "DOPPLER_TESTICULAR_BILATERAL": ["NORMAL"],
        "DOPPLER_VENOSO": ["NORMAL"],
        "FAST": ["NORMAL"],
        "FAST_PORTATIL": ["NORMAL"],
        "HIGADO_Y_VIAS_BILIARES": ["NORMAL"],
        "INGUINAL": ["BILATERAL","IZQ_NORMAL","UN_SOLO_LADO"],
        "MAMA": ["NORMAL","BIRADS2"],
        "MUSCULOESQUELETICO": ["BRAZO","CADERA_ADULTO", "CADERA_NEONATAL","CODO","HOMBRO","MANO","MUÑECA","PIE","PIERNA","RODILLA","TAMIZ_CADERA","TOBILLO"],
        "OBSTETRICO": ["0-12","13-24","24-36","PERINATO_MORFOLOGICO"],
        "PARED_ABDOMINAL": ["NORMAL", "SIN_LESION"],
        "PELVICO": ["NORMAL"],
        "PORTATIL": ["OTRO"],
        "PROSTATA": ["NORMAL"],
        "RENAL": ["NORMAL"],
        "TEJIDOS_BLANDOS": ["NORMAL"],
        "TESTICULAR": ["NORMAL"],
        "TRANSFONTANELAR": ["NORMAL"],
        "TRANSVAGINAL": ["NORMAL"]
    },
    "RADIOGRAFIA": {
        "*": ["OTRO","CRANEO","DEDO","MANO","MUÑECA","PIERNA","RODILLA", "TORAX",]    
    },
    "TOMOGRAFIA": {
        "SIMPLE": ["OTRO","CRANEO","DEDO","MANO","MUÑECA","PIERNA","RODILLA", "TORAX",],
        "CONTRASTADA": ["OTRO","CRANEO","DEDO","MANO","MUÑECA","PIERNA","RODILLA", "TORAX",]  
    },
    "OTROS": {
        "CISTOGRAMA": ["*"],
        "COLONGIOGRAFIA_POR_SONDA_EN_T": ["*"],
        "ESOFAGOGRAMA": ["*"],
        "HISTEROSALPINGOGRAFIA": ["*"],
        "PRUEBA_DE_BOYDEN": ["*"],
        "SERIE_ESOFAGO_GASTRO_DUODENAL": ["*"],
        "TRANSITO_INTESTINAL":["*"],
        "URETROGRAFIA":["*"],
        "UROGRAFIA_EXCRETORA":["*"]
    }
}

# Create a dictionary mapping combinations (tuples) to file paths
  # Replace these paths with your actual Word document paths
file_mapping = {
      ("ULTRASONIDO", "ABDOMINAL", "NORMAL"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ABDOMINAL.docx,",
      ("ULTRASONIDO", "ABDOMINAL", "ADENITIS_MESENTERICA"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ABDOMINAL adenitis mesenterica.docx",
      ("ULTRASONIDO", "ABDOMINAL", "ESTEATOSIS"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ABDOMINAL ESTEATOSIS.docx",
      ("ULTRASONIDO", "ABDOMINAL", "NEFROPATIA_CRONICA"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ABDOMINAL NEFROPATIA CRONICA.docx",
      ("ULTRASONIDO", "CUELLO","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\CUELLO_y_TIROIDES.docx",
      ("ULTRASONIDO", "DOPPLER_ABDOMINAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER ABDOMINAL.docx",
      ("ULTRASONIDO", "DOPPLER_ARTERIAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER ARTERIAL.docx",
      ("ULTRASONIDO", "DOPPLER_CAROTIDEO","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER CAROTIDEO.docx",
      ("ULTRASONIDO", "DOPPLER_EXTREMIDAD","NORMAL" ): r"",#falta machote o especificar
      ("ULTRASONIDO", "DOPPLER_HEPATICO","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER HEPÁTICO.docx",
      ("ULTRASONIDO", "DOPPLER_RENAL_BILATERAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER RENAL NORMAL.docx",
      ("ULTRASONIDO", "DOPPLER_RENAL_TRANSPLANTE","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER RENAL NORMAL.docx",
      ("ULTRASONIDO", "DOPPLER_TESTICULAR_BILATERAL","NORMAL" ): r"",#falta machote
      ("ULTRASONIDO", "DOPPLER_VENOSO","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\DOPPLER VENOSO DE MIEMBRO PELVICO.docx",
      ("ULTRASONIDO", "FAST","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\FAST ABDOMINAL.docx",
      ("ULTRASONIDO", "FAST_PORTATIL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\FAST ABDOMINAL.docx",
      ("ULTRASONIDO", "HIGADO_Y_VIAS_BILIARES","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\HIGADO Y VIAS BILIARES.docx",
      ("ULTRASONIDO", "INGUINAL","BILATERAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\INGUINAL bilateral.docx",
      ("ULTRASONIDO", "INGUINAL","IZQ_NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\INGUINAL izquierdo normal.docx",
      ("ULTRASONIDO", "INGUINAL","UN_SOLO_LADO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\INGUINAL un solo lado.docx",
      ("ULTRASONIDO", "MAMA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\MAMA.docx",
      ("ULTRASONIDO", "MAMA","BIRADS2" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\MAMA BIRADS 2.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","BRAZO" ): r"",#falta machote
      ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_ADULTO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\US CADERA ADULTO.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_NEONATAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\US Cadera neonatal.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","CODO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\US CODO.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","HOMBRO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\HOMBRO.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","MANO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\MANO.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","MUÑECA" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\MUÑECA.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","PIE" ): r"",#falta machote
      ("ULTRASONIDO", "MUSCULOESQUELETICO","PIERNA" ): r"",#falta machote
      ("ULTRASONIDO", "MUSCULOESQUELETICO","RODILLA" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\RODILLA.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","TAMIZ_CADERA" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\TAMIZ DE CADERA\Machote tamiz.docx",
      ("ULTRASONIDO", "MUSCULOESQUELETICO","TOBILLO" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\TOBILLO.docx",
      ("ULTRASONIDO", "OBSTETRICO", "0-12"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\OBSTETRICO 0-12.docx",
      ("ULTRASONIDO", "OBSTETRICO", "13-24"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\OBSTETRICO 13-24.docx",
      ("ULTRASONIDO", "OBSTETRICO", "24-36"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\OBSTETRICO 24-36.docx",
      ("ULTRASONIDO", "OBSTETRICO", "PERINATO_MORFOLOGICO"): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\OBSTETRICO PERINATO MORFOLOGICO.docx",
      ("ULTRASONIDO", "PARED_ABDOMINAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\PARED ABDOMINAL.docx",
      ("ULTRASONIDO", "PARED_ABDOMINAL","SIN_LESION" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\PARED ABDOMINAL sin lesion.docx",
      ("ULTRASONIDO", "PELVICO","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\PELVICO.docx",
      ("ULTRASONIDO", "PORTATIL","OTRO" ): r"",#falta crear opciones
      ("ULTRASONIDO", "PORTATIL","FAST" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\FAST ABDOMINAL.docx",
      ("ULTRASONIDO", "PROSTATA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\PROSTATA.docx",
      ("ULTRASONIDO", "RENAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\RENAL.docx",
      ("ULTRASONIDO", "TEJIDOS_BLANDOS","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ULTRASONIDO DE TEJIDOS BLANDOS.docx",
      ("ULTRASONIDO", "TESTICULAR","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\TESTICULAR.docx",
      ("ULTRASONIDO", "TRANSFONTANELAR","NORMAL" ): r"",#falta machote
      ("ULTRASONIDO", "TRANSVAGINAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\PELVICO TRANSVAGINAL.docx",
      ("OTROS", "CISTOGRAMA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\CISTOGRAMA DE CHOQUE.docx",
      ("OTROS", "COLONGIOGRAFIA_POR_SONDA_EN_T","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\COLONGIOGRAFÍA POR SONDA EN T.docx",
      ("OTROS", "ESOFAGOGRAMA","NORMAL" ): r"",#falta machote
      ("OTROS", "HISTEROSALPINGOGRAFIA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\HISTEROSALPINGOGRAFIA 2.docx",
      ("OTROS", "PRUEBA_DE_BOYDEN","NORMAL" ): r"",#falta machote
      ("OTROS", "SERIE_ESOFAGO_GASTRO_DUODENAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\SERIE ESOFAGO GASTRO DUODENAL.docx",
      ("OTROS", "TRANSITO_INTESTINAL","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\TRANSITO INTESTINAL.docx",
      ("OTROS", "URETROGRAFIA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\URETROGRAFÍA RETROGRADA.docx",
      ("OTROS", "UROGRAFIA_EXCRETORA","NORMAL" ): r"C:\Users\USUARIO\Documents\DR. JOSAFAT\ESPECIALES\UROGRAFIA EXCRETORA.docx",

      # Add more combinations as needed
  }




#falta crear lógica para cuando un estudio solo acepta cita o urgencias
Estudio_ID = {
    ("ULTRASONIDO", "ABDOMINAL", "NORMAL", "CITADO"): "us_abd",
    ("ULTRASONIDO", "ABDOMINAL", "NORMAL", "URGENCIAS"): "us_abd_urg",
    ("ULTRASONIDO", "ABDOMINAL", "ADENITIS_MESENTERICA", "CITADO"): "us_abd",
    ("ULTRASONIDO", "ABDOMINAL", "ADENITIS_MESENTERICA", "URGENCIAS"): "us_abd_urg",
    ("ULTRASONIDO", "ABDOMINAL", "ESTEATOSIS","CITADO"): "us_abd",
    ("ULTRASONIDO", "ABDOMINAL", "ESTEATOSIS","URGENCIAS"): "us_abd_urg",
    ("ULTRASONIDO", "ABDOMINAL", "NEFROPATIA_CRONICA","CITADO"): "us_abd",
    ("ULTRASONIDO", "ABDOMINAL", "NEFROPATIA_CRONICA","URGENCIAS"): "us_abd_urg",
    ("ULTRASONIDO", "CUELLO", "NORMAL","CITADO"): "us_cue_tir",
    ("ULTRASONIDO", "CUELLO", "NORMAL","URGENCIAS"): "us_cue_tir_urg",
    ("ULTRASONIDO", "DOPPLER_ABDOMINAL", "NORMAL","CITADO"): "us_Doppler_abd",
    ("ULTRASONIDO", "DOPPLER_ABDOMINAL", "NORMAL","URGENCIAS"): "us_Doppler_abd_urg",
    ("ULTRASONIDO", "DOPPLER_ARTERIAL", "NORMAL","CITADO"): "us_Doppler_art",
    ("ULTRASONIDO", "DOPPLER_ARTERIAL", "NORMAL","URGENCIAS"): "us_Doppler_art_urg",
    ("ULTRASONIDO", "DOPPLER_CAROTIDEO", "NORMAL","CITADO"): "us_Doppler_carot",
    ("ULTRASONIDO", "DOPPLER_CAROTIDEO", "NORMAL","URGENCIAS"): "us_Doppler_carot_urg",
    ("ULTRASONIDO", "DOPPLER_EXTREMIDAD", "NORMAL","CITADO"): "us_Doppler_ext",
    ("ULTRASONIDO", "DOPPLER_EXTREMIDAD", "NORMAL","URGENCIAS"): "us_Doppler_ext_urg",
    ("ULTRASONIDO", "DOPPLER_HEPATICO", "NORMAL","CITADO"): "us_Doppler_hep",
    ("ULTRASONIDO", "DOPPLER_HEPATICO", "NORMAL","URGENCIAS"): "us_Doppler_hep_urg",
    ("ULTRASONIDO", "DOPPLER_RENAL_BILATERAL","NORMAL","CITADO" ): "us_Dopp_ren_bi",
    ("ULTRASONIDO", "DOPPLER_RENAL_BILATERAL","NORMAL","URGENCIAS" ): "us_Dopp_ren_bi_urg",
    ("ULTRASONIDO", "DOPPLER_RENAL_TRANSPLANTE","NORMAL","CITADO" ): "us_Dopp_ren_Tr",
    ("ULTRASONIDO", "DOPPLER_RENAL_TRANSPLANTE","NORMAL","URGENCIAS" ): "us_Dopp_ren_Tr_urg",
    ("ULTRASONIDO", "DOPPLER_TESTICULAR_BILATERAL","NORMAL","CITADO" ): "us_Dopp_test_bi",
    ("ULTRASONIDO", "DOPPLER_TESTICULAR_BILATERAL","NORMAL","URGENCIAS" ): "us_Dopp_test_bi_urg",
    ("ULTRASONIDO", "DOPPLER_VENOSO","NORMAL","CITADO" ): "us_Dopp_veno",
    ("ULTRASONIDO", "DOPPLER_VENOSO","NORMAL","URGENCIAS" ): "us_Dopp_veno_urg",
    ("ULTRASONIDO", "FAST", "NORMAL","CITADO"): "us_FAST_urg",#solo urg
    ("ULTRASONIDO", "FAST", "NORMAL","URGENCIAS"): "us_FAST_urg",#solo urg
    ("ULTRASONIDO", "FAST_PORTATIL", "NORMAL","CITADO"): "us_FASTPort_urg",#solo urg
    ("ULTRASONIDO", "FAST_PORTATIL", "NORMAL","URGENCIAS"): "us_FASTPort_urg",#solo urg
    ("ULTRASONIDO", "HIGADO_Y_VIAS_BILIARES", "NORMAL","CITADO"): "us_hyvb",
    ("ULTRASONIDO", "HIGADO_Y_VIAS_BILIARES", "NORMAL","URGENCIAS"): "us_hyvb_urg",
    ("ULTRASONIDO", "INGUINAL","BILATERAL","CITADO"): "us_ingui",
    ("ULTRASONIDO", "INGUINAL","BILATERAL","URGENCIAS"): "us_ingui_urg",
    ("ULTRASONIDO", "INGUINAL","IZQ_NORMAL","CITADO"): "us_ingui",
    ("ULTRASONIDO", "INGUINAL","IZQ_NORMAL","URGENCIAS"): "us_ingui_urg",
    ("ULTRASONIDO", "INGUINAL","UN_SOLO_LADO","CITADO"): "us_ingui",
    ("ULTRASONIDO", "INGUINAL","UN_SOLO_LADO","URGENCIAS"): "us_ingui_urg",
    ("ULTRASONIDO", "MAMA","NORMAL","CITADO"): "us_mama",
    ("ULTRASONIDO", "MAMA","NORMAL","URGENCIAS"): "us_mama_urg",
    ("ULTRASONIDO", "MAMA","BIRADS2","CITADO"): "us_mama",
    ("ULTRASONIDO", "MAMA","BIRADS2","URGENCIAS"): "us_mama_urg",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","BRAZO","CITADO"): "us_brazo",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","BRAZO","URGENCIAS"): "us_brazo_urg",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_ADULTO","CITADO"): "us_cadeAdult",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_ADULTO","URGENCIAS"): "us_cadeAdult_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_NEONATAL","CITADO"): "us_cadeNeo",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CADERA_NEONATAL","URGENCIAS"): "us_cadeNeo_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CODO","CITADO"): "us_codo",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","CODO","URGENCIAS"): "us_codo_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","HOMBRO","CITADO"): "us_hombro",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","HOMBRO","URGENCIAS"): "us_hombro_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","MANO","CITADO"): "us_mano",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","MANO","URGENCIAS"): "us_mano_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","MUÑECA","CITADO"): "us_muñeca",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","MUÑECA","URGENCIAS"): "us_muñeca_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","PIE","CITADO"): "us_pie",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","PIE","URGENCIAS"): "us_pie_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","PIERNA","CITADO"): "us_pierna",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","PIERNA","URGENCIAS"): "us_pierna_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","RODILLA","CITADO"): "us_rod",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","RODILLA","URGENCIAS"): "us_rod_urg",  
    ("ULTRASONIDO", "MUSCULOESQUELETICO","TAMIZ_CADERA","CITADO"): "us_tamiz",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","TAMIZ_CADERA","URGENCIAS"): "us_tamiz_urg",     
    ("ULTRASONIDO", "MUSCULOESQUELETICO","TOBILLO","CITADO"): "us_tobillo",
    ("ULTRASONIDO", "MUSCULOESQUELETICO","TOBILLO","URGENCIAS"): "us_tobillo_urg",
    ("ULTRASONIDO", "OBSTETRICO", "0-12","CITADO"): "us_obst",
    ("ULTRASONIDO", "OBSTETRICO", "0-12","URGENCIAS"): "us_obst_urg",
    ("ULTRASONIDO", "OBSTETRICO", "13-24","CITADO"): "us_obst",
    ("ULTRASONIDO", "OBSTETRICO", "13-24","URGENCIAS"): "us_obst_urg",
    ("ULTRASONIDO", "OBSTETRICO", "24-36","CITADO"): "us_obst",
    ("ULTRASONIDO", "OBSTETRICO", "24-36","URGENCIAS"): "us_obst_urg",
    ("ULTRASONIDO", "OBSTETRICO", "PERINATO_MORFOLOGICO","CITADO"): "us_obst",
    ("ULTRASONIDO", "OBSTETRICO", "PERINATO_MORFOLOGICO","URGENCIAS"): "us_obst_urg",
    ("ULTRASONIDO", "PARED_ABDOMINAL","NORMAL","CITADO"): "us_P_abd",
    ("ULTRASONIDO", "PARED_ABDOMINAL","NORMAL","URGENCIAS"): "us_P_abd_urg",
    ("ULTRASONIDO", "PARED_ABDOMINAL","SIN_LESION","CITADO"): "us_P_abd",
    ("ULTRASONIDO", "PARED_ABDOMINAL","SIN_LESION","URGENCIAS"): "us_P_abd_urg",
    ("ULTRASONIDO", "PELVICO","NORMAL","CITADO"): "us_pel",
    ("ULTRASONIDO", "PELVICO","NORMAL","URGENCIAS"): "us_pel_urg",
    ("ULTRASONIDO", "PORTATIL","OTRO","CITADO"): "us_Porta_urg",#solo urg
    ("ULTRASONIDO", "PORTATIL","OTRO","URGENCIAS"): "us_Port_urg",#solo urg
    ("ULTRASONIDO", "PORTATIL","FAST","CITADO"): "us_FASR_urg",
    ("ULTRASONIDO", "PORTATIL","FAST","URGENCIAS"): "us_FAST_urg",
    ("ULTRASONIDO", "PROSTATA","NORMAL","CITADO"): "us_prosta",
    ("ULTRASONIDO", "PROSTATA","NORMAL","URGENCIAS"): "us_prosta_urg",
    ("ULTRASONIDO", "RENAL","NORMAL","CITADO"): "us_renal",
    ("ULTRASONIDO", "RENAL","NORMAL","URGENCIAS"): "us_renal_urg",
    ("ULTRASONIDO", "TEJIDOS_BLANDOS","NORMAL","CITADO"): "us_tej_blan",
    ("ULTRASONIDO", "TEJIDOS_BLANDOS","NORMAL","URGENCIAS"): "us_tej_blan_urg",
    ("ULTRASONIDO", "TESTICULAR","NORMAL","CITADO"): "us_test",
    ("ULTRASONIDO", "TESTICULAR","NORMAL","URGENCIAS"): "us_test_urg",
    ("ULTRASONIDO", "TRANSFONTANELAR","NORMAL","CITADO" ): "us_transfo",
    ("ULTRASONIDO", "TRANSFONTANELAR","NORMAL","URGENCIAS" ): "us_transfo_urg",
    ("ULTRASONIDO", "TRANSVAGINAL","NORMAL","CITADO"): "us_tvagin",
    ("ULTRASONIDO", "TRANSVAGINAL","NORMAL","URGENCIAS"): "us_tvagin_urg",
    ("OTROS", "CISTOGRAMA","NORMAL","CITADO"): "cistog",#solo cita
    ("OTROS", "CISTOGRAMA","NORMAL","URGENCIAS"):"cistog",#solo cita
    ("OTROS", "COLONGIOGRAFIA_POR_SONDA_EN_T","NORMAL","CITADO"): "Colo_sonda_T",#solo cita
    ("OTROS", "COLONGIOGRAFIA_POR_SONDA_EN_T","NORMAL","CITADO"): "Colo_sonda_T",#solo cita
    ("OTROS", "ESOFAGOGRAMA","NORMAL","CITADO"): "Esofagograma",#solo cita
    ("OTROS", "ESOFAGOGRAMA","NORMAL","CITADO"): "Esofagograma",#solo cita
    ("OTROS", "HISTEROSALPINGOGRAFIA","NORMAL","CITADO"): "histerosalpi",#solo cita
    ("OTROS", "HISTEROSALPINGOGRAFIA","NORMAL","CITADO"): "histerosalpi",#solo cita
    ("OTROS", "PRUEBA_DE_BOYDEN","NORMAL","CITADO"): "Pr_Boyden_cita",
    ("OTROS", "PRUEBA_DE_BOYDEN","NORMAL","CITADO"): "Pr_Boyden_urg",
    ("OTROS", "SERIE_ESOFAGO_GASTRO_DUODENAL","NORMAL","CITADO"): "Seri_E_gast_duo",#solo cita
    ("OTROS", "SERIE_ESOFAGO_GASTRO_DUODENAL","NORMAL","CITADO"): "Seri_E_gast_duo",#solo cita
    ("OTROS", "TRANSITO_INTESTINAL","NORMAL","CITADO"): "Transi_Int",#solo cita
    ("OTROS", "TRANSITO_INTESTINAL","NORMAL","CITADO"): "Transi_Int",#solo cita
    ("OTROS", "URETROGRAFIA","NORMAL","CITADO"): "uretrograf",#solo cita
    ("OTROS", "URETROGRAFIA","NORMAL","CITADO"): "uretrograf",#solo cita
    ("OTROS", "UROGRAFIA_EXCRETORA","NORMAL","CITADO"): "urogr_excre",#solo cita
    ("OTROS", "UROGRAFIA_EXCRETORA","NORMAL","CITADO"): "urogr_excre",#solo cita
}
#falta crear lógica para cuando un estudio solo acepta cita o urgencias
#_______________Costo Paciente________________
precios_base = {
    "ABDOMINAL": ("700", "1400"),
    "CUELLO": ("700", "1400"),
    "DOPPLER_ABDOMINAL": ("2300", "2900"),
    "DOPPLER_ARTERIAL": ("1800", "2500"),
    "DOPPLER_CAROTIDEO": ("2300", "2900"),
    "DOPPLER_EXTREMIDAD": ("1800", "2500"),
    "DOPPLER_HEPATICO": ("2300", "2900"),
    "DOPPLER_RENAL_BILATERAL": ("2300", "2900"),
    "DOPPLER_RENAL_TRANSPLANTE": ("2300", "2900"),
    "DOPPLER_TESTICULAR_BILATERAL": ("2100", "2800"),
    "DOPPLER_VENOSO":("1800", "2500"),
    "FAST": ("1800", "1800"),
    "FAST_PORTATIL": ("2200", "2200"),
    "HIGADO_Y_VIAS_BILIARES": ("600", "1200"),
    "INGUINAL": ("700", "1400"),
    "MAMA": ("700", "1400"),
    "MUSCULOESQUELETICO": ("800", "1500"),
    "OBSTETRICO": ("600", "1200"),
    "PARED_ABDOMINAL": ("700", "1400"),
    "PELVICO": ("600", "1200"),
    "PORTATIL": ("2000", "2000"),
    "PROSTATA": ("700", "1400"),
    "RENAL": ("600", "1200"),
    "TEJIDOS_BLANDOS": ("700", "1400"),
    "TESTICULAR": ("700", "1400"),
    "TRANSFONTANELAR": ("1200", "1400"),
    "TRANSVAGINAL": ("700", "1400")
}

# 2. Automatically generate your original structure
Precios_E = {}
for estudio, (citado, urg) in precios_base.items():
    Precios_E[("ULTRASONIDO", estudio, "CITADO")] = citado
    Precios_E[("ULTRASONIDO", estudio, "URGENCIAS")] = urg
#excepcion
Precios_P_Boyden = {
        ("OTROS","PRUEBA_DE_BOYDEN","CITADO"): "1000",
        ("OTROS","PRUEBA_DE_BOYDEN","URGENCIAS"): "2000"
}
Precios_R_T_O = {
    ("TOMOGRAFIA", "SIMPLE"): "0",
    ("TOMOGRAFIA", "CONTRASTADA"): "0",
    ("RADIOGRAFIA", "*"): "0",
    ("OTROS","CISTOGRAMA"): "3250",
    ("OTROS","COLONGIOGRAFIA_POR_SONDA_EN_T"): "3250",
    ("OTROS","ESOFAGOGRAMA"): "3250",
    ("OTROS","HISTEROSALPINGOGRAFIA"): "3250",
    ("OTROS","SERIE_ESOFAGO_GASTRO_DUODENAL"): "3250",
    ("OTROS","TRANSITO_INTESTINAL"): "3250",
    ("OTROS","URETROGRAFIA"): "3250",
    ("OTROS","UROGRAFIA_EXCRETORA"): "3250",
}




#falta crear lógica para cuando un estudio solo acepta cita o urgencias
#_______________COBROS JOS________________
cobros_jos = {
    "ABDOMINAL": ("300", "900"),
    "CUELLO": ("300", "900"),
    "DOPPLER_ABDOMINAL": ("1500", "1600"),
    "DOPPLER_ARTERIAL": ("1100", "1600"),
    "DOPPLER_CAROTIDEO": ("1500", "1600"),
    "DOPPLER_EXTREMIDAD": ("1100", "1600"),
    "DOPPLER_HEPATICO": ("1500", "1600"),
    "DOPPLER_RENAL_BILATERAL": ("1500", "1600"),
    "DOPPLER_RENAL_TRANSPLANTE": ("1500", "1600"),
    "DOPPLER_TESTICULAR_BILATERAL": ("1400", "1500"),
    "DOPPLER_VENOSO":("1100", "1600"),
    "FAST": ("1200", "1200"),#solo urgencias
    "FAST_PORTATIL": ("1600", "1600"),##solo urgencias
    "HIGADO_Y_VIAS_BILIARES": ("270", "800"),
    "INGUINAL": ("300", "900"),
    "MAMA": ("300", "900"),
    "MUSCULOESQUELETICO": ("400", "950"),
    "OBSTETRICO": ("270", "800"),
    "PARED_ABDOMINAL": ("300", "900"),
    "PELVICO": ("270", "800"),
    "PORTATIL": ("1400", "1400"),##solo urgencias
    "PROSTATA": ("300", "900"),
    "RENAL": ("270", "800"),
    "TEJIDOS_BLANDOS": ("300", "900"),
    "TESTICULAR": ("300", "900"),
    "TRANSFONTANELAR": ("800", "900"),
    "TRANSVAGINAL": ("300", "900")
}

Cobros_E = {}
for estudio, (citado, urg) in cobros_jos.items():
    Cobros_E[("ULTRASONIDO", estudio, "CITADO")] = citado
    Cobros_E[("ULTRASONIDO", estudio, "URGENCIAS")] = urg
#excepcion
Cobros_P_Boyden = {
        ("OTROS","PRUEBA_DE_BOYDEN","CITADO"): "500",
        ("OTROS","PRUEBA_DE_BOYDEN","URGENCIAS"): "1400"
}

Cobros_R_T_O_Jos = {
    ("RADIOGRAFIA", "*",): "180",
    ("TOMOGRAFIA", "SIMPLE"): "600",
    ("TOMOGRAFIA", "CONTRASTADA"): "700",
    ("OTROS","CISTOGRAMA"): "1800",
    ("OTROS","COLONGIOGRAFIA_POR_SONDA_EN_T"): "1800",
    ("OTROS","ESOFAGOGRAMA"): "1800",
    ("OTROS","HISTEROSALPINGOGRAFIA"): "1800",
    ("OTROS","SERIE_ESOFAGO_GASTRO_DUODENAL"): "1800",
    ("OTROS","TRANSITO_INTESTINAL"):  "1800",
    ("OTROS","URETROGRAFIA"): "1800",
    ("OTROS","UROGRAFIA_EXCRETORA"): "1800",

}


  



