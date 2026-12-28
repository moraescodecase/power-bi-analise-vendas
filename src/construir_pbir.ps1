$ErrorActionPreference = "Stop"
$root     = "c:\VDDPBI\VDDPBI-TP3"
$backup   = Join-Path $root "original\_backup_com_medidas.pbix"
$pbixPath = Join-Path $root "reports\Analise_de_Vendas.pbix"
$logoPath = Join-Path $root "assets\logo_infnet_pbi.png"

# Close any running PBIDesktop cleanly
Get-Process PBIDesktop -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

# Start from the clean Power BI 2.160 backup containing the 16 DAX measures
Copy-Item $backup $pbixPath -Force

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Lit([string]$v) { return @{ expr = @{ Literal = @{ Value = $v } } } }
function ColorSolid([string]$hex) { return @{ solid = @{ color = (Lit "'$hex'") } } }
function MeasureColor([string]$entity, [string]$prop) {
  return @{
    solid = @{
      color = @{
        expr = @{
          Measure = @{
            Expression = @{ SourceRef = @{ Entity = $entity } }
            Property   = $prop
          }
        }
      }
    }
  }
}
function ColField([string]$entity, [string]$prop) {
  return @{ Column = @{ Expression = @{ SourceRef = @{ Entity = $entity } }; Property = $prop } }
}
function MeasField([string]$entity, [string]$prop) {
  return @{ Measure = @{ Expression = @{ SourceRef = @{ Entity = $entity } }; Property = $prop } }
}

$vSchema = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.15.0/schema.json"

function Wrap-Visual {
  param([string]$Name, [double]$X, [double]$Y, [double]$W, [double]$H, [int]$Z, [hashtable]$VisualBody)
  return @{
    '$schema' = $vSchema
    name      = $Name
    position  = @{ x = $X; y = $Y; z = $Z; height = $H; width = $W; tabOrder = $Z }
    visual    = $VisualBody
  }
}

function Std-VcObjects([string]$Title, [string]$TitleColor = "#213664", [string]$TitleSize = "10.5") {
  return @{
    title = @( @{
      properties = @{
        show      = (Lit "true")
        text      = (Lit "'$Title'")
        fontColor = (ColorSolid $TitleColor)
        fontSize  = (Lit "'$TitleSize'")
        alignment = (Lit "'left'")
      }
    } )
    background = @( @{ properties = @{ show = (Lit "true"); color = (ColorSolid "#FFFFFF"); transparency = (Lit "0D") } } )
    border     = @( @{ properties = @{ show = (Lit "true"); color = (ColorSolid "#D9E4F4"); radius = (Lit "6D") } } )
  }
}

# ------------------------------------------------------------------
# 1. Theme JSON (Paleta Oficial da Logo do Instituto Infnet)
# ------------------------------------------------------------------
$themeObj = @{
  name = "Tema Instituto Infnet"
  dataColors = @("#213664", "#156EB7", "#5E87C5", "#8FA7D6", "#5C5C61", "#173865", "#C2CDE9", "#3B82C4")
  background = "#FFFFFF"
  foreground = "#213664"
  tableAccent = "#156EB7"
  good = "#00875A"
  neutral = "#5C5C61"
  bad = "#C92A2A"
}
$themeJson = $themeObj | ConvertTo-Json -Depth 10
Set-Content (Join-Path $root "src\Tema_Infnet.json") -Value $themeJson -Encoding UTF8

# ------------------------------------------------------------------
# 2. Build all 12 PBIR 2.0 Visuals
# ------------------------------------------------------------------
$visualsMap = [ordered]@{}

# (A) Header Background Rectangle
$visualsMap["vis_header_bg"] = Wrap-Visual -Name "vis_header_bg" -X 16 -Y 12 -W 1248 -H 70 -Z 100 -VisualBody @{
  visualType = "basicShape"
  objects = @{
    general = @( @{ properties = @{ shapeType = (Lit "'rectangle'") } } )
    fill    = @( @{ properties = @{ show = (Lit "true"); fillColor = (ColorSolid "#FFFFFF"); transparency = (Lit "0D") } } )
    line    = @( @{ properties = @{ lineColor = (ColorSolid "#156EB7"); weight = (Lit "2D"); roundEdge = (Lit "6D") } } )
  }
  visualContainerObjects = @{
    background = @( @{ properties = @{ show = (Lit "false") } } )
    border     = @( @{ properties = @{ show = (Lit "false") } } )
  }
  drillFilterOtherVisuals = $true
}

# (B) Infnet Logo Image
$visualsMap["vis_logo_infnet"] = Wrap-Visual -Name "vis_logo_infnet" -X 28 -Y 20 -W 206 -H 54 -Z 200 -VisualBody @{
  visualType = "image"
  objects = @{
    general = @( @{
      properties = @{
        imageUrl = @{
          expr = @{
            ResourcePackageItem = @{
              PackageName = "RegisteredResources"
              PackageType = 1
              ItemName    = "logo_infnet_pbi.png"
            }
          }
        }
      }
    } )
    "image-scaling" = @( @{ properties = @{ imageScalingType = (Lit "'Fit'") } } )
  }
  visualContainerObjects = @{
    background = @( @{ properties = @{ show = (Lit "false") } } )
    border     = @( @{ properties = @{ show = (Lit "false") } } )
  }
  drillFilterOtherVisuals = $true
}

# (C) Report Title & Subtitle Textbox
$visualsMap["vis_titulo_relatorio"] = Wrap-Visual -Name "vis_titulo_relatorio" -X 245 -Y 18 -W 1005 -H 58 -Z 300 -VisualBody @{
  visualType = "textbox"
  objects = @{
    general = @( @{
      properties = @{
        paragraphs = @(
          @{
            horizontalTextAlignment = "right"
            textRuns = @( @{
              value = "Análise de Vendas — Visão Executiva"
              textStyle = @{ fontWeight = "bold"; fontFamily = "Segoe UI"; fontSize = "17pt"; color = "#213664" }
            } )
          },
          @{
            horizontalTextAlignment = "right"
            textRuns = @( @{
              value = "Instituto Infnet  •  Engenharia de Dados"
              textStyle = @{ fontFamily = "Segoe UI"; fontSize = "9.5pt"; color = "#5C5C61" }
            } )
          }
        )
      }
    } )
  }
  visualContainerObjects = @{
    background = @( @{ properties = @{ show = (Lit "false") } } )
    border     = @( @{ properties = @{ show = (Lit "false") } } )
  }
  drillFilterOtherVisuals = $true
}

# (D) 5 Big Numbers (Cards) with Conditional Formatting
function Add-Card([string]$Name, [double]$X, [int]$Z, [string]$Title, [string]$Measure, [string]$ColorMeas = "", [int]$Units = 1) {
  $lblColor = if ($ColorMeas) { MeasureColor "Métricas" $ColorMeas } else { ColorSolid "#213664" }
  $visualsMap[$Name] = Wrap-Visual -Name $Name -X $X -Y 96 -W 238 -H 102 -Z $Z -VisualBody @{
    visualType = "card"
    query = @{
      queryState = @{
        Values = @{
          projections = @( @{
            field    = (MeasField "Métricas" $Measure)
            queryRef = "Métricas.$Measure"
          } )
        }
      }
    }
    objects = @{
      labels = @( @{
        properties = @{
          color             = $lblColor
          fontSize          = (Lit "24D")
          labelDisplayUnits = (Lit "${Units}D")
        }
      } )
      categoryLabels = @( @{ properties = @{ show = (Lit "false") } } )
    }
    visualContainerObjects = (Std-VcObjects $Title "#5C5C61" "10")
    drillFilterOtherVisuals = $true
  }
}

Add-Card "vis_kpi_qtd"    16   1000 "Quantidade de Itens"     "b. Quantidade de Itens"       ""                        1
Add-Card "vis_kpi_venda"  268  1100 "Valor de Venda"          "a. Valor de Venda"            ""                        0
Add-Card "vis_kpi_medio"  521  1200 "Valor Médio por Item"    "m. Valor Médio"               ""                        1
Add-Card "vis_kpi_cresc"  773  1300 "Crescimento Vendas A.A." "i. Crescimento de Venda A.A." "n. Cor Crescimento A.A." 1
Add-Card "vis_kpi_margem" 1026 1400 "% Margem (Meta: 20%)"    "k. Margem"                    "o. Cor Margem vs Meta"   1

# (E) Evolução Temporal (Dual-Axis Column & Line Combo Chart)
$visualsMap["vis_evolucao_temporal"] = Wrap-Visual -Name "vis_evolucao_temporal" -X 16 -Y 212 -W 472 -H 244 -Z 2000 -VisualBody @{
  visualType = "lineClusteredColumnComboChart"
  query = @{
    queryState = @{
      Category = @{ projections = @( @{ field = (ColField "Dimensão Data" "Ano"); queryRef = "Dimensão Data.Ano"; active = $true } ) }
      Y        = @{ projections = @( @{ field = (MeasField "Métricas" "a. Valor de Venda"); queryRef = "Métricas.a. Valor de Venda"; displayName = "Valor de Venda" } ) }
      Y2       = @{ projections = @( @{ field = (MeasField "Métricas" "k. Margem"); queryRef = "Métricas.k. Margem"; displayName = "% Margem" } ) }
    }
    sortDefinition = @{
      sort = @( @{ field = (ColField "Dimensão Data" "Ano"); direction = "Ascending" } )
      isDefaultSort = $false
    }
  }
  objects = @{
    legend = @( @{ properties = @{ show = (Lit "true"); position = (Lit "'Top'"); fontSize = (Lit "8D") } } )
    categoryAxis = @( @{ properties = @{ show = (Lit "true"); showAxisTitle = (Lit "false"); fontSize = (Lit "8D") } } )
    valueAxis = @( @{
      properties = @{
        show             = (Lit "true")
        showAxisTitle    = (Lit "false")
        secShow          = (Lit "true")
        secShowAxisTitle = (Lit "false")
        fontSize         = (Lit "8D")
        secFontSize      = (Lit "8D")
      }
    } )
    dataPoint = @(
      @{ selector = @{ metadata = "Métricas.a. Valor de Venda" }; properties = @{ fill = (ColorSolid "#213664") } },
      @{ selector = @{ metadata = "Métricas.k. Margem" };         properties = @{ fill = (ColorSolid "#156EB7") } }
    )
    lineStyles = @( @{ properties = @{ strokeWidth = (Lit "3D"); showMarker = (Lit "true"); markerSize = (Lit "4D") } } )
  }
  visualContainerObjects = (Std-VcObjects "Evolução Temporal: Valor de Venda e % Margem")
  drillFilterOtherVisuals = $true
}

# (F) Distribuição (Scatter Chart: Quantidade de Itens x % Margem + Linha Constante Meta 20%)
$visualsMap["vis_distribuicao"] = Wrap-Visual -Name "vis_distribuicao" -X 502 -Y 212 -W 452 -H 244 -Z 2100 -VisualBody @{
  visualType = "scatterChart"
  query = @{
    queryState = @{
      Category = @{ projections = @( @{ field = (ColField "Produtos" "Produto"); queryRef = "Produtos.Produto" } ) }
      Series   = @{ projections = @( @{ field = (ColField "Produtos" "Categorias"); queryRef = "Produtos.Categorias" } ) }
      X        = @{ projections = @( @{ field = (MeasField "Métricas" "b. Quantidade de Itens"); queryRef = "Métricas.b. Quantidade de Itens"; displayName = "Qtd. Itens" } ) }
      Y        = @{ projections = @( @{ field = (MeasField "Métricas" "k. Margem"); queryRef = "Métricas.k. Margem"; displayName = "% Margem" } ) }
    }
  }
  objects = @{
    legend = @( @{ properties = @{ show = (Lit "true"); position = (Lit "'Top'"); fontSize = (Lit "8D") } } )
    categoryAxis = @( @{ properties = @{ show = (Lit "true"); showAxisTitle = (Lit "true"); fontSize = (Lit "8D") } } )
    valueAxis    = @( @{ properties = @{ show = (Lit "true"); showAxisTitle = (Lit "true"); fontSize = (Lit "8D") } } )
    y1AxisReferenceLine = @( @{
      selector = @{ id = "1" }
      properties = @{
        show                        = (Lit "true")
        displayName                 = (Lit "'Meta 20%'")
        value                       = (Lit "0.2D")
        lineColor                   = (ColorSolid "#C92A2A")
        transparency                = (Lit "10D")
        style                       = (Lit "'dashed'")
        position                    = (Lit "'front'")
        dataLabelShow               = (Lit "true")
        dataLabelColor              = (ColorSolid "#C92A2A")
        dataLabelText               = (Lit "'both'")
        dataLabelHorizontalPosition = (Lit "'right'")
        dataLabelVerticalPosition   = (Lit "'above'")
      }
    } )
  }
  visualContainerObjects = (Std-VcObjects "Distribuição: Qtd. Itens × % Margem (Meta 20%)")
  drillFilterOtherVisuals = $true
}

# (G) Composição / Participação do Total por Categoria (Donut Chart)
$visualsMap["vis_composicao_categoria"] = Wrap-Visual -Name "vis_composicao_categoria" -X 968 -Y 212 -W 296 -H 244 -Z 2200 -VisualBody @{
  visualType = "donutChart"
  query = @{
    queryState = @{
      Category = @{ projections = @( @{ field = (ColField "Produtos" "Categorias"); queryRef = "Produtos.Categorias" } ) }
      Y        = @{ projections = @( @{ field = (MeasField "Métricas" "a. Valor de Venda"); queryRef = "Métricas.a. Valor de Venda"; displayName = "Valor de Venda" } ) }
    }
    sortDefinition = @{
      sort = @( @{ field = (MeasField "Métricas" "a. Valor de Venda"); direction = "Descending" } )
      isDefaultSort = $false
    }
  }
  objects = @{
    legend = @( @{ properties = @{ show = (Lit "true"); position = (Lit "'BottomCenter'"); fontSize = (Lit "8D") } } )
    labels = @( @{ properties = @{ show = (Lit "true"); labelStyle = (Lit "'Category, percent of total'"); fontSize = (Lit "8D") } } )
  }
  visualContainerObjects = (Std-VcObjects "Participação de Vendas por Categoria")
  drillFilterOtherVisuals = $true
}

# (H) Tabela Detalhada (Ordenada Descrescente por Valor de Venda + Formatação Condicional em % Margem)
$visualsMap["vis_tabela_produtos"] = Wrap-Visual -Name "vis_tabela_produtos" -X 16 -Y 470 -W 1248 -H 236 -Z 3000 -VisualBody @{
  visualType = "tableEx"
  query = @{
    queryState = @{
      Values = @{
        projections = @(
          @{ field = (ColField  "Produtos" "Produto");                queryRef = "Produtos.Produto";                displayName = "Nome do Produto" },
          @{ field = (ColField  "Produtos" "Categorias");             queryRef = "Produtos.Categorias";             displayName = "Categoria do Produto" },
          @{ field = (ColField  "Produtos" "Segmento");               queryRef = "Produtos.Segmento";               displayName = "Segmento do Produto" },
          @{ field = (MeasField "Métricas" "b. Quantidade de Itens"); queryRef = "Métricas.b. Quantidade de Itens"; displayName = "Qtd. Itens Vendidos" },
          @{ field = (MeasField "Métricas" "a. Valor de Venda");      queryRef = "Métricas.a. Valor de Venda";      displayName = "Valor de Venda" },
          @{ field = (MeasField "Métricas" "k. Margem");              queryRef = "Métricas.k. Margem";              displayName = "% Margem" }
        )
      }
    }
    sortDefinition = @{
      sort = @( @{ field = (MeasField "Métricas" "a. Valor de Venda"); direction = "Descending" } )
      isDefaultSort = $false
    }
  }
  objects = @{
    columnHeaders = @( @{
      properties = @{
        fontColor  = (ColorSolid "#FFFFFF")
        backColor  = (ColorSolid "#213664")
        fontSize   = (Lit "9.5D")
        fontFamily = (Lit "'Segoe UI Semibold'")
      }
    } )
    values = @(
      @{
        properties = @{
          fontColorPrimary   = (ColorSolid "#202020")
          backColorPrimary   = (ColorSolid "#FFFFFF")
          fontColorSecondary = (ColorSolid "#202020")
          backColorSecondary = (ColorSolid "#F4F7FC")
          fontSize           = (Lit "9D")
        }
      },
      @{
        selector = @{
          data = @( @{ dataViewWildcard = @{ matchingOption = 1 } } )
          metadata = "Métricas.k. Margem"
        }
        properties = @{
          fontColor = (MeasureColor "Métricas" "o. Cor Margem vs Meta")
          backColor = (MeasureColor "Métricas" "p. Cor Fundo Margem")
        }
      }
    )
    columnWidth = @(
      @{ selector = @{ metadata = "Produtos.Produto" };                properties = @{ value = (Lit "320D") } },
      @{ selector = @{ metadata = "Produtos.Categorias" };             properties = @{ value = (Lit "190D") } },
      @{ selector = @{ metadata = "Produtos.Segmento" };               properties = @{ value = (Lit "190D") } },
      @{ selector = @{ metadata = "Métricas.b. Quantidade de Itens" }; properties = @{ value = (Lit "165D") } },
      @{ selector = @{ metadata = "Métricas.a. Valor de Venda" };      properties = @{ value = (Lit "185D") } },
      @{ selector = @{ metadata = "Métricas.k. Margem" };              properties = @{ value = (Lit "165D") } }
    )
    total = @( @{
      properties = @{
        totals    = (Lit "true")
        fontColor = (ColorSolid "#213664")
        backColor = (ColorSolid "#D9E4F4")
        fontSize  = (Lit "9.5D")
      }
    } )
    grid = @( @{
      properties = @{
        gridHorizontal      = (Lit "true")
        gridHorizontalColor = (ColorSolid "#D9E4F4")
        gridVertical        = (Lit "false")
        outlineColor        = (ColorSolid "#156EB7")
        outlineWeight       = (Lit "1D")
      }
    } )
  }
  visualContainerObjects = (Std-VcObjects "Detalhamento de Produtos (Ordenado por Valor de Venda Decrescente • % Margem vs. Meta 20%)")
  drillFilterOtherVisuals = $true
}

# ------------------------------------------------------------------
# 3. Page JSON (with DataFilter interactions between ALL data visuals)
# ------------------------------------------------------------------
$sources = @("vis_evolucao_temporal", "vis_distribuicao", "vis_composicao_categoria", "vis_tabela_produtos")
$targets = @("vis_kpi_qtd", "vis_kpi_venda", "vis_kpi_medio", "vis_kpi_cresc", "vis_kpi_margem", "vis_evolucao_temporal", "vis_distribuicao", "vis_composicao_categoria", "vis_tabela_produtos")
$interactions = @()
foreach ($s in $sources) {
  foreach ($t in $targets) {
    if ($s -ne $t) {
      $interactions += @{ source = $s; target = $t; type = "DataFilter" }
    }
  }
}

$pageObj = @{
  '$schema'     = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
  name          = "ReportSectionAnaliseVendas"
  displayName   = "Análise de Vendas"
  displayOption = "FitToPage"
  height        = 720
  width         = 1280
  objects       = @{
    background = @( @{ properties = @{ color = (ColorSolid "#F4F7FC"); transparency = (Lit "0D") } } )
    outspace   = @( @{ properties = @{ color = (ColorSolid "#E2E8F0"); transparency = (Lit "0D") } } )
  }
  visualInteractions = $interactions
}

$pagesMetaObj = @{
  '$schema'      = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json"
  pageOrder      = @("ReportSectionAnaliseVendas")
  activePageName = "ReportSectionAnaliseVendas"
}

# ------------------------------------------------------------------
# 4. Report JSON (Theme Infnet + Logo + 5 Report-Level Filters!)
# ------------------------------------------------------------------
function New-PbirFilter([string]$Name, [string]$Entity, [string]$Prop, [string]$DisplayName) {
  return @{
    name             = $Name
    displayName      = $DisplayName
    field            = (ColField $Entity $Prop)
    type             = "Categorical"
    howCreated       = "User"
    isHiddenInViewMode = $false
  }
}

$reportObj = @{
  '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.4.0/schema.json"
  themeCollection = @{
    baseTheme = @{
      name = "CY18SU07"
      reportVersionAtImport = @{ visual = "1.8.36"; report = "2.0.36"; page = "1.3.36" }
      type = "SharedResources"
    }
    customTheme = @{
      name = "Tema_Infnet.json"
      reportVersionAtImport = @{ visual = "2.15.0"; report = "3.4.0"; page = "2.1.0" }
      type = "RegisteredResources"
    }
  }
  filterConfig = @{
    filters = @(
      (New-PbirFilter "flt_data"       "Dimensão Data" "Data"         "Data"),
      (New-PbirFilter "flt_pais"       "Localizacao"   "Pais"         "País"),
      (New-PbirFilter "flt_categoria"  "Produtos"      "Categorias"   "Categoria"),
      (New-PbirFilter "flt_segmento"   "Produtos"      "Segmento"     "Segmento"),
      (New-PbirFilter "flt_fabricante" "Fabricante"    "Manufacturer" "Fabricante")
    )
  }
  objects = @{
    section      = @( @{ properties = @{ verticalAlignment = (Lit "'Top'") } } )
    outspacePane = @( @{ properties = @{ expanded = (Lit "true") } } )
  }
  resourcePackages = @(
    @{
      name = "SharedResources"
      type = "SharedResources"
      items = @( @{ name = "CY18SU07"; path = "BaseThemes/CY18SU07.json"; type = "BaseTheme" } )
    },
    @{
      name = "RegisteredResources"
      type = "RegisteredResources"
      items = @(
        @{ name = "Tema_Infnet.json";    path = "Tema_Infnet.json";    type = "CustomTheme" },
        @{ name = "logo_infnet_pbi.png"; path = "logo_infnet_pbi.png"; type = "Image" }
      )
    }
  )
  settings = @{
    useStylableVisualContainerHeader = $true
    exportDataMode                   = "AllowSummarized"
    defaultDrillFilterOtherVisuals   = $true
    allowChangeFilterTypes           = $true
    useEnhancedTooltips              = $true
  }
  linguisticSchemaSyncVersion = 2
}

$versionObj = @{
  '$schema' = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json"
  version   = "2.0.0"
}

# ------------------------------------------------------------------
# 5. Write everything into PBIX package cleanly
# ------------------------------------------------------------------
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$zip = [System.IO.Compression.ZipFile]::Open($pbixPath, [System.IO.Compression.ZipArchiveMode]::Update)

function Set-ZipBytes($z, [string]$entryName, [byte[]]$bytes) {
  $old = $z.GetEntry($entryName)
  if ($old) { $old.Delete() }
  $e = $z.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
  $s = $e.Open()
  $s.Write($bytes, 0, $bytes.Length)
  $s.Close()
}
function Set-ZipJson($z, [string]$entryName, $obj) {
  $txt = $obj | ConvertTo-Json -Depth 25 -Compress
  Set-ZipBytes $z $entryName ($utf8NoBom.GetBytes($txt))
}

# Remove all old Report/definition/* and legacy Report/Layout and SecurityBindings
$toDelete = @($zip.Entries | Where-Object {
  $_.FullName -like "Report/definition/*" -or
  $_.FullName -eq "Report/Layout" -or
  $_.FullName -eq "SecurityBindings"
})
foreach ($d in $toDelete) { $d.Delete() }

# Write PBIR 2.0 files
Set-ZipJson $zip "Report/definition/version.json" $versionObj
Set-ZipJson $zip "Report/definition/report.json"  $reportObj
Set-ZipJson $zip "Report/definition/pages/pages.json" $pagesMetaObj
Set-ZipJson $zip "Report/definition/pages/ReportSectionAnaliseVendas/page.json" $pageObj

foreach ($kv in $visualsMap.GetEnumerator()) {
  Set-ZipJson $zip "Report/definition/pages/ReportSectionAnaliseVendas/visuals/$($kv.Key)/visual.json" $kv.Value
}

# Write RegisteredResources (Infnet Theme & Logo)
Set-ZipBytes $zip "Report/StaticResources/RegisteredResources/Tema_Infnet.json" ($utf8NoBom.GetBytes($themeJson))
Set-ZipBytes $zip "Report/StaticResources/RegisteredResources/logo_infnet_pbi.png" ([System.IO.File]::ReadAllBytes($logoPath))

# Ensure [Content_Types].xml includes png and json defaults
$ctXml = '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="" /><Default Extension="png" ContentType="" /><Override PartName="/Version" ContentType="" /><Override PartName="/DiagramLayout" ContentType="" /><Override PartName="/Settings" ContentType="application/json" /><Override PartName="/Metadata" ContentType="application/json" /><Override PartName="/Report/LinguisticSchema" ContentType="" /><Override PartName="/DataModel" ContentType="" /></Types>'
Set-ZipBytes $zip "[Content_Types].xml" ($utf8NoBom.GetBytes($ctXml))

$zip.Dispose()

Write-Output ("PBIR 2.0 PBIX GERADO COM SUCESSO: {0} ({1} bytes)" -f $pbixPath, (Get-Item $pbixPath).Length)
Write-Output ("Visuais PBIR: {0} | Interacoes DataFilter: {1} | Filtros globais: 5" -f $visualsMap.Count, $interactions.Count)
