$ErrorActionPreference = "Stop"
$root     = "c:\VDDPBI\VDDPBI-TP3"
$pbixPath = Join-Path $root "reports\Analise_de_Vendas.pbix"
$logoPath = Join-Path $root "assets\logo_infnet_pbi.png"

# Ensure PBIDesktop is closed before editing PBIX zip
$running = Get-Process PBIDesktop -ErrorAction SilentlyContinue
if ($running) {
  throw "Feche o Power BI Desktop (apos salvar com Ctrl+S) antes de executar construir_layout_pbix.ps1!"
}

# Backup saved PBIX (which already contains the 16 DAX measures)
Copy-Item $pbixPath (Join-Path $root "original\_backup_com_medidas.pbix") -Force

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ------------------------------------------------------------------
# 1. Theme JSON (Paleta Oficial da Logo do Instituto Infnet)
# ------------------------------------------------------------------
$themeObj = @{
  name = "Tema Instituto Infnet"
  dataColors = @(
    "#213664",
    "#156EB7",
    "#5E87C5",
    "#8FA7D6",
    "#5C5C61",
    "#173865",
    "#C2CDE9",
    "#3B82C4"
  )
  background = "#FFFFFF"
  foreground = "#213664"
  tableAccent = "#156EB7"
  good = "#00875A"
  neutral = "#5C5C61"
  bad = "#C92A2A"
  textClasses = @{
    callout = @{ fontFace = "Segoe UI Bold"; fontSize = 24; color = "#213664" }
    title   = @{ fontFace = "Segoe UI Semibold"; fontSize = 11; color = "#213664" }
    header  = @{ fontFace = "Segoe UI Semibold"; fontSize = 10; color = "#FFFFFF" }
    label   = @{ fontFace = "Segoe UI"; fontSize = 9; color = "#5C5C61" }
  }
  visualStyles = @{
    "*" = @{
      "*" = @{
        background = @( @{ show = $true; color = @{ solid = @{ color = "#FFFFFF" } }; transparency = 0 } )
        border     = @( @{ show = $true; color = @{ solid = @{ color = "#D9E4F4" } }; radius = 6 } )
        visualHeader = @( @{ foreground = @{ solid = @{ color = "#213664" } } } )
        title      = @( @{
          show = $true
          fontColor = @{ solid = @{ color = "#213664" } }
          fontFamily = "Segoe UI Semibold"
          fontSize = 11
        } )
      }
    }
    page = @{
      "*" = @{
        background = @( @{ color = @{ solid = @{ color = "#F4F7FC" } }; transparency = 0 } )
      }
    }
  }
}
$themeJson = $themeObj | ConvertTo-Json -Depth 12
Set-Content (Join-Path $root "src\Tema_Infnet.json") -Value $themeJson -Encoding UTF8

# ------------------------------------------------------------------
# Helpers to build valid Power BI Desktop visualContainers
# ------------------------------------------------------------------
function New-LiteralExpr([string]$lit) {
  return @{ expr = @{ Literal = @{ Value = $lit } } }
}

function New-ColorSolid([string]$hex) {
  return @{ solid = @{ color = (New-LiteralExpr "'$hex'") } }
}

function New-MeasureColorSolid([string]$entity, [string]$measure) {
  return @{
    solid = @{
      color = @{
        expr = @{
          Measure = @{
            Expression = @{ SourceRef = @{ Entity = $entity } }
            Property   = $measure
          }
        }
      }
    }
  }
}

function New-CardVisual {
  param(
    [string]$Name, [double]$X, [double]$Y, [double]$W, [double]$H, [int]$Z,
    [string]$Title, [string]$MeasureName, [string]$ColorMeasure = "", [int]$DisplayUnits = 0
  )

  $labelColorProp = if ($ColorMeasure) {
    New-MeasureColorSolid "Métricas" $ColorMeasure
  } else {
    New-ColorSolid "#213664"
  }

  $vcObjects = @{
    title = @( @{
      properties = @{
        show       = (New-LiteralExpr "true")
        text       = (New-LiteralExpr "'$Title'")
        fontColor  = (New-ColorSolid "#5C5C61")
        fontSize   = (New-LiteralExpr "10D")
        alignment  = (New-LiteralExpr "'left'")
      }
    } )
    background = @( @{
      properties = @{
        show  = (New-LiteralExpr "true")
        color = (New-ColorSolid "#FFFFFF")
      }
    } )
    border = @( @{
      properties = @{
        show   = (New-LiteralExpr "true")
        color  = (New-ColorSolid "#D9E4F4")
        radius = (New-LiteralExpr "6D")
      }
    } )
  }

  $objects = @{
    labels = @( @{
      properties = @{
        color        = $labelColorProp
        fontSize     = (New-LiteralExpr "24D")
        labelDisplayUnits = (New-LiteralExpr "${DisplayUnits}D")
      }
    } )
    categoryLabels = @( @{
      properties = @{
        show = (New-LiteralExpr "false")
      }
    } )
  }

  $cfg = @{
    name = $Name
    layouts = @( @{
      id = 0
      position = @{ x = $X; y = $Y; z = $Z; width = $W; height = $H; tabOrder = $Z }
    } )
    singleVisual = @{
      visualType = "card"
      projections = @{
        Values = @( @{ queryRef = "Métricas.$MeasureName" } )
      }
      prototypeQuery = @{
        Version = 2
        From = @( @{ Name = "m"; Entity = "Métricas"; Type = 0 } )
        Select = @( @{
          Measure = @{
            Expression = @{ SourceRef = @{ Source = "m" } }
            Property   = $MeasureName
          }
          Name = "Métricas.$MeasureName"
        } )
      }
      drillFilterOtherVisuals = $true
      objects   = $objects
      vcObjects = $vcObjects
    }
  }

  return @{
    x = $X; y = $Y; z = $Z; width = $W; height = $H
    config  = ($cfg | ConvertTo-Json -Depth 20 -Compress)
    filters = "[]"
  }
}

# ------------------------------------------------------------------
# 2. Build all Visual Containers (1280 x 720, clean 14px grid)
# ------------------------------------------------------------------
$visuals = @()

# (A) Header Background Shape (x=16, y=12, w=1248, h=70)
$hdrShapeCfg = @{
  name = "vis_header_bg"
  layouts = @( @{ id = 0; position = @{ x = 16; y = 12; z = 100; width = 1248; height = 70; tabOrder = 100 } } )
  singleVisual = @{
    visualType = "basicShape"
    drillFilterOtherVisuals = $true
    objects = @{
      general = @( @{ properties = @{ shapeType = (New-LiteralExpr "'rectangle'") } } )
      fill    = @( @{ properties = @{ show = (New-LiteralExpr "true"); fillColor = (New-ColorSolid "#FFFFFF"); transparency = (New-LiteralExpr "0D") } } )
      line    = @( @{ properties = @{ lineColor = (New-ColorSolid "#156EB7"); weight = (New-LiteralExpr "2D"); roundEdge = (New-LiteralExpr "6D") } } )
    }
    vcObjects = @{
      background = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
    }
  }
}
$visuals += @{ x=16; y=12; z=100; width=1248; height=70; config=($hdrShapeCfg | ConvertTo-Json -Depth 15 -Compress); filters="[]" }

# (B) Infnet Logo Image (x=28, y=20, w=206, h=54)
$logoImgCfg = @{
  name = "vis_logo_infnet"
  layouts = @( @{ id = 0; position = @{ x = 28; y = 20; z = 200; width = 206; height = 54; tabOrder = 200 } } )
  singleVisual = @{
    visualType = "image"
    drillFilterOtherVisuals = $true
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
      "image-scaling" = @( @{ properties = @{ imageScalingType = (New-LiteralExpr "'Fit'") } } )
    }
    vcObjects = @{
      background = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
    }
  }
}
$visuals += @{ x=28; y=20; z=200; width=206; height=54; config=($logoImgCfg | ConvertTo-Json -Depth 15 -Compress); filters="[]" }

# (C) Report Title & Subtitle Textbox (x=250, y=18, w=996, h=58)
$titleCfg = @{
  name = "vis_titulo_relatorio"
  layouts = @( @{ id = 0; position = @{ x = 250; y = 18; z = 300; width = 996; height = 58; tabOrder = 300 } } )
  singleVisual = @{
    visualType = "textbox"
    drillFilterOtherVisuals = $true
    objects = @{
      general = @( @{
        properties = @{
          paragraphs = @(
            @{
              horizontalTextAlignment = "right"
              textRuns = @( @{
                value = "Análise de Vendas — Visão Executiva"
                textStyle = @{ fontWeight = "bold"; fontFamily = "Segoe UI"; fontSize = "18pt"; color = "#213664" }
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
    vcObjects = @{
      background = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "false") } } )
    }
  }
}
$visuals += @{ x=250; y=18; z=300; width=996; height=58; config=($titleCfg | ConvertTo-Json -Depth 15 -Compress); filters="[]" }

# (D) Row 1 — 5 Big Numbers (y=96, h=102, w=238, gap=14.5)
$visuals += New-CardVisual -Name "vis_kpi_qtd"     -X 16   -Y 96 -W 238 -H 102 -Z 1000 -Title "Quantidade de Itens"     -MeasureName "b. Quantidade de Itens"      -DisplayUnits 1
$visuals += New-CardVisual -Name "vis_kpi_venda"   -X 268  -Y 96 -W 238 -H 102 -Z 1100 -Title "Valor de Venda"          -MeasureName "a. Valor de Venda"           -DisplayUnits 0
$visuals += New-CardVisual -Name "vis_kpi_medio"   -X 521  -Y 96 -W 238 -H 102 -Z 1200 -Title "Valor Médio por Item"    -MeasureName "m. Valor Médio"              -DisplayUnits 1
$visuals += New-CardVisual -Name "vis_kpi_cresc"   -X 773  -Y 96 -W 238 -H 102 -Z 1300 -Title "Crescimento Vendas A.A." -MeasureName "i. Crescimento de Venda A.A." -ColorMeasure "n. Cor Crescimento A.A." -DisplayUnits 1
$visuals += New-CardVisual -Name "vis_kpi_margem"  -X 1026 -Y 96 -W 238 -H 102 -Z 1400 -Title "% Margem (Meta: 20%)"    -MeasureName "k. Margem"                   -ColorMeasure "o. Cor Margem vs Meta"   -DisplayUnits 1

# (E) Row 2 Left — Evolução Temporal (Eixo Duplo: Colunas Valor de Venda + Linha % Margem)
$comboCfg = @{
  name = "vis_evolucao_temporal"
  layouts = @( @{ id = 0; position = @{ x = 16; y = 212; z = 2000; width = 472; height = 244; tabOrder = 2000 } } )
  singleVisual = @{
    visualType = "lineClusteredColumnComboChart"
    projections = @{
      Category = @( @{ queryRef = "Dimensão Data.Ano"; active = $true } )
      Y        = @( @{ queryRef = "Métricas.a. Valor de Venda" } )
      Y2       = @( @{ queryRef = "Métricas.k. Margem" } )
    }
    prototypeQuery = @{
      Version = 2
      From = @(
        @{ Name = "d"; Entity = "Dimensão Data"; Type = 0 },
        @{ Name = "m"; Entity = "Métricas"; Type = 0 }
      )
      Select = @(
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "d" } }; Property = "Ano" };               Name = "Dimensão Data.Ano" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "a. Valor de Venda" }; Name = "Métricas.a. Valor de Venda" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "k. Margem" };         Name = "Métricas.k. Margem" }
      )
      OrderBy = @(
        @{ Direction = 1; Expression = @{ Column = @{ Expression = @{ SourceRef = @{ Source = "d" } }; Property = "Ano" } } }
      )
    }
    drillFilterOtherVisuals = $true
    objects = @{
      legend = @( @{ properties = @{ show = (New-LiteralExpr "true"); position = (New-LiteralExpr "'Top'"); fontSize = (New-LiteralExpr "8D") } } )
      categoryAxis = @( @{ properties = @{ show = (New-LiteralExpr "true"); showAxisTitle = (New-LiteralExpr "false"); fontSize = (New-LiteralExpr "8D") } } )
      valueAxis = @( @{
        properties = @{
          show = (New-LiteralExpr "true")
          showAxisTitle = (New-LiteralExpr "false")
          secShow = (New-LiteralExpr "true")
          secShowAxisTitle = (New-LiteralExpr "false")
          fontSize = (New-LiteralExpr "8D")
          secFontSize = (New-LiteralExpr "8D")
        }
      } )
      dataPoint = @(
        @{ selector = @{ metadata = "Métricas.a. Valor de Venda" }; properties = @{ fill = (New-ColorSolid "#213664") } },
        @{ selector = @{ metadata = "Métricas.k. Margem" };         properties = @{ fill = (New-ColorSolid "#156EB7") } }
      )
      lineStyles = @( @{ properties = @{ strokeWidth = (New-LiteralExpr "3D"); showMarker = (New-LiteralExpr "true"); markerSize = (New-LiteralExpr "4D") } } )
    }
    vcObjects = @{
      title = @( @{ properties = @{ show = (New-LiteralExpr "true"); text = (New-LiteralExpr "'Evolução Temporal: Valor de Venda e % Margem'"); fontColor = (New-ColorSolid "#213664"); fontSize = (New-LiteralExpr "10.5D") } } )
      background = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#FFFFFF") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#D9E4F4"); radius = (New-LiteralExpr "6D") } } )
    }
  }
}
$visuals += @{ x=16; y=212; z=2000; width=472; height=244; config=($comboCfg | ConvertTo-Json -Depth 20 -Compress); filters="[]" }

# (F) Row 2 Center — Distribuição (Quantidade de Itens x % Margem + Linha Constante Meta 20%)
$scatterCfg = @{
  name = "vis_distribuicao"
  layouts = @( @{ id = 0; position = @{ x = 502; y = 212; z = 2100; width = 452; height = 244; tabOrder = 2100 } } )
  singleVisual = @{
    visualType = "scatterChart"
    projections = @{
      Category = @( @{ queryRef = "Produtos.Produto" } )
      Series   = @( @{ queryRef = "Produtos.Categorias" } )
      X        = @( @{ queryRef = "Métricas.b. Quantidade de Itens" } )
      Y        = @( @{ queryRef = "Métricas.k. Margem" } )
    }
    prototypeQuery = @{
      Version = 2
      From = @(
        @{ Name = "p"; Entity = "Produtos"; Type = 0 },
        @{ Name = "m"; Entity = "Métricas"; Type = 0 }
      )
      Select = @(
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Produto" };              Name = "Produtos.Produto" },
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Categorias" };           Name = "Produtos.Categorias" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "b. Quantidade de Itens" }; Name = "Métricas.b. Quantidade de Itens" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "k. Margem" };            Name = "Métricas.k. Margem" }
      )
    }
    drillFilterOtherVisuals = $true
    objects = @{
      legend = @( @{ properties = @{ show = (New-LiteralExpr "true"); position = (New-LiteralExpr "'Top'"); fontSize = (New-LiteralExpr "8D") } } )
      categoryAxis = @( @{ properties = @{ show = (New-LiteralExpr "true"); showAxisTitle = (New-LiteralExpr "true"); fontSize = (New-LiteralExpr "8D") } } )
      valueAxis    = @( @{ properties = @{ show = (New-LiteralExpr "true"); showAxisTitle = (New-LiteralExpr "true"); fontSize = (New-LiteralExpr "8D") } } )
      yAxisConstantLine = @( @{
        selector = @{ id = "1" }
        properties = @{
          show               = (New-LiteralExpr "true")
          displayName        = (New-LiteralExpr "'Meta 20%'")
          value              = (New-LiteralExpr "0.2D")
          lineColor          = (New-ColorSolid "#C92A2A")
          transparency       = (New-LiteralExpr "10D")
          style              = (New-LiteralExpr "'dashed'")
          position           = (New-LiteralExpr "'front'")
          dataLabelShow      = (New-LiteralExpr "true")
          dataLabelColor     = (New-ColorSolid "#C92A2A")
          dataLabelText      = (New-LiteralExpr "'both'")
          dataLabelHorizontalPosition = (New-LiteralExpr "'right'")
          dataLabelVerticalPosition   = (New-LiteralExpr "'above'")
        }
      } )
    }
    vcObjects = @{
      title = @( @{ properties = @{ show = (New-LiteralExpr "true"); text = (New-LiteralExpr "'Distribuição: Qtd. Itens × % Margem (Meta 20%)'"); fontColor = (New-ColorSolid "#213664"); fontSize = (New-LiteralExpr "10.5D") } } )
      background = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#FFFFFF") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#D9E4F4"); radius = (New-LiteralExpr "6D") } } )
    }
  }
}
$visuals += @{ x=502; y=212; z=2100; width=452; height=244; config=($scatterCfg | ConvertTo-Json -Depth 20 -Compress); filters="[]" }

# (G) Row 2 Right — Composição / Participação do Total por Categoria (Donut Chart)
$donutCfg = @{
  name = "vis_composicao_categoria"
  layouts = @( @{ id = 0; position = @{ x = 968; y = 212; z = 2200; width = 296; height = 244; tabOrder = 2200 } } )
  singleVisual = @{
    visualType = "donutChart"
    projections = @{
      Category = @( @{ queryRef = "Produtos.Categorias" } )
      Y        = @( @{ queryRef = "Métricas.a. Valor de Venda" } )
    }
    prototypeQuery = @{
      Version = 2
      From = @(
        @{ Name = "p"; Entity = "Produtos"; Type = 0 },
        @{ Name = "m"; Entity = "Métricas"; Type = 0 }
      )
      Select = @(
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Categorias" };        Name = "Produtos.Categorias" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "a. Valor de Venda" }; Name = "Métricas.a. Valor de Venda" }
      )
      OrderBy = @(
        @{ Direction = 2; Expression = @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "a. Valor de Venda" } } }
      )
    }
    drillFilterOtherVisuals = $true
    objects = @{
      legend = @( @{ properties = @{ show = (New-LiteralExpr "true"); position = (New-LiteralExpr "'BottomCenter'"); fontSize = (New-LiteralExpr "8D") } } )
      labels = @( @{ properties = @{ show = (New-LiteralExpr "true"); labelStyle = (New-LiteralExpr "'Category, percent of total'"); fontSize = (New-LiteralExpr "8D") } } )
    }
    vcObjects = @{
      title = @( @{ properties = @{ show = (New-LiteralExpr "true"); text = (New-LiteralExpr "'Participação de Vendas por Categoria'"); fontColor = (New-ColorSolid "#213664"); fontSize = (New-LiteralExpr "10.5D") } } )
      background = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#FFFFFF") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#D9E4F4"); radius = (New-LiteralExpr "6D") } } )
    }
  }
}
$visuals += @{ x=968; y=212; z=2200; width=296; height=244; config=($donutCfg | ConvertTo-Json -Depth 20 -Compress); filters="[]" }

# (H) Row 3 — Detalhamento (Tabela ordenada decrescente por Valor de Venda + Formatação Condicional em % Margem)
$tableCfg = @{
  name = "vis_tabela_produtos"
  layouts = @( @{ id = 0; position = @{ x = 16; y = 470; z = 3000; width = 1248; height = 236; tabOrder = 3000 } } )
  singleVisual = @{
    visualType = "tableEx"
    projections = @{
      Values = @(
        @{ queryRef = "Produtos.Produto" },
        @{ queryRef = "Produtos.Categorias" },
        @{ queryRef = "Produtos.Segmento" },
        @{ queryRef = "Métricas.b. Quantidade de Itens" },
        @{ queryRef = "Métricas.a. Valor de Venda" },
        @{ queryRef = "Métricas.k. Margem" }
      )
    }
    prototypeQuery = @{
      Version = 2
      From = @(
        @{ Name = "p"; Entity = "Produtos"; Type = 0 },
        @{ Name = "m"; Entity = "Métricas"; Type = 0 }
      )
      Select = @(
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Produto" };               Name = "Produtos.Produto" },
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Categorias" };            Name = "Produtos.Categorias" },
        @{ Column  = @{ Expression = @{ SourceRef = @{ Source = "p" } }; Property = "Segmento" };              Name = "Produtos.Segmento" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "b. Quantidade de Itens" }; Name = "Métricas.b. Quantidade de Itens" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "a. Valor de Venda" };     Name = "Métricas.a. Valor de Venda" },
        @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "k. Margem" };             Name = "Métricas.k. Margem" }
      )
      OrderBy = @(
        @{ Direction = 2; Expression = @{ Measure = @{ Expression = @{ SourceRef = @{ Source = "m" } }; Property = "a. Valor de Venda" } } }
      )
    }
    columnProperties = @{
      "Produtos.Produto"                = @{ displayName = "Nome do Produto" }
      "Produtos.Categorias"             = @{ displayName = "Categoria do Produto" }
      "Produtos.Segmento"               = @{ displayName = "Segmento do Produto" }
      "Métricas.b. Quantidade de Itens" = @{ displayName = "Qtd. Itens Vendidos" }
      "Métricas.a. Valor de Venda"      = @{ displayName = "Valor de Venda" }
      "Métricas.k. Margem"              = @{ displayName = "% Margem" }
    }
    drillFilterOtherVisuals = $true
    objects = @{
      columnHeaders = @( @{
        properties = @{
          fontColor  = (New-ColorSolid "#FFFFFF")
          backColor  = (New-ColorSolid "#213664")
          fontSize   = (New-LiteralExpr "9.5D")
          fontFamily = (New-LiteralExpr "'Segoe UI Semibold'")
        }
      } )
      values = @(
        @{
          properties = @{
            fontColorPrimary   = (New-ColorSolid "#202020")
            backColorPrimary   = (New-ColorSolid "#FFFFFF")
            fontColorSecondary = (New-ColorSolid "#202020")
            backColorSecondary = (New-ColorSolid "#F4F7FC")
            fontSize           = (New-LiteralExpr "9D")
          }
        },
        @{
          selector = @{ metadata = "Métricas.k. Margem" }
          properties = @{
            fontColor = (New-MeasureColorSolid "Métricas" "o. Cor Margem vs Meta")
            backColor = (New-MeasureColorSolid "Métricas" "p. Cor Fundo Margem")
          }
        }
      )
      total = @( @{
        properties = @{
          totals    = (New-LiteralExpr "true")
          fontColor = (New-ColorSolid "#213664")
          backColor = (New-ColorSolid "#D9E4F4")
          fontSize  = (New-LiteralExpr "9.5D")
        }
      } )
      grid = @( @{
        properties = @{
          gridHorizontal       = (New-LiteralExpr "true")
          gridHorizontalColor  = (New-ColorSolid "#D9E4F4")
          gridVertical         = (New-LiteralExpr "false")
          outlineColor         = (New-ColorSolid "#156EB7")
          outlineWeight        = (New-LiteralExpr "1D")
        }
      } )
    }
    vcObjects = @{
      title = @( @{ properties = @{ show = (New-LiteralExpr "true"); text = (New-LiteralExpr "'Detalhamento de Produtos (Ordenado por Valor de Venda Decrescente • % Margem vs. Meta 20%)'"); fontColor = (New-ColorSolid "#213664"); fontSize = (New-LiteralExpr "10.5D") } } )
      background = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#FFFFFF") } } )
      border     = @( @{ properties = @{ show = (New-LiteralExpr "true"); color = (New-ColorSolid "#D9E4F4"); radius = (New-LiteralExpr "6D") } } )
    }
  }
}
$visuals += @{ x=16; y=470; z=3000; width=1248; height=236; config=($tableCfg | ConvertTo-Json -Depth 20 -Compress); filters="[]" }

# ------------------------------------------------------------------
# 3. Visual Interactions: ALL data visuals FILTER each other (type = 1)
# ------------------------------------------------------------------
$interactiveSources = @("vis_evolucao_temporal", "vis_distribuicao", "vis_composicao_categoria", "vis_tabela_produtos")
$interactiveTargets = @("vis_kpi_qtd", "vis_kpi_venda", "vis_kpi_medio", "vis_kpi_cresc", "vis_kpi_margem", "vis_evolucao_temporal", "vis_distribuicao", "vis_composicao_categoria", "vis_tabela_produtos")
$interactions = @()
foreach ($src in $interactiveSources) {
  foreach ($tgt in $interactiveTargets) {
    if ($src -ne $tgt) {
      $interactions += @{ source = $src; target = $tgt; type = 1 } # 1 = Filter
    }
  }
}

$sectionConfig = @{
  relationships = $interactions
  objects = @{
    background = @( @{ properties = @{ color = (New-ColorSolid "#F4F7FC"); transparency = (New-LiteralExpr "0D") } } )
  }
}

# ------------------------------------------------------------------
# 4. Report-Level Filters ("Filtros em todas as páginas")
#    Data, País, Categoria, Segmento, Fabricante
# ------------------------------------------------------------------
function New-ReportFilter {
  param([string]$Name, [string]$Entity, [string]$Property, [string]$DisplayName, [int]$Ordinal)
  return @{
    name        = $Name
    displayName = $DisplayName
    expression  = @{
      Column = @{
        Expression = @{ SourceRef = @{ Entity = $Entity } }
        Property   = $Property
      }
    }
    type             = "Categorical"
    howCreated       = 1
    isHiddenInViewMode = $false
    ordinal          = $Ordinal
  }
}

$reportFilters = @(
  (New-ReportFilter "flt_data"       "Dimensão Data" "Data"         "Data"       0),
  (New-ReportFilter "flt_pais"       "Localizacao"   "Pais"         "País"       1),
  (New-ReportFilter "flt_categoria"  "Produtos"      "Categorias"   "Categoria"  2),
  (New-ReportFilter "flt_segmento"   "Produtos"      "Segmento"     "Segmento"   3),
  (New-ReportFilter "flt_fabricante" "Fabricante"    "Manufacturer" "Fabricante" 4)
)

# ------------------------------------------------------------------
# 5. Assemble Full Report/Layout JSON
# ------------------------------------------------------------------
$reportConfig = @{
  version = "5.59"
  themeCollection = @{
    baseTheme   = @{ name = "CY18SU07"; version = "5.59"; type = 2 }
    customTheme = @{ name = "Tema_Infnet.json"; version = "5.59"; type = 1 }
  }
  activeSectionIndex = 0
  defaultDrillFilterOtherVisuals = $true
  settings = @{
    useNewFilterPaneExperience       = $true
    allowChangeFilterTypes           = $true
    useStylableVisualContainerHeader = $true
    exportDataMode                   = 1
  }
  objects = @{
    outspacePane = @( @{
      properties = @{
        expanded = (New-LiteralExpr "true")
      }
    } )
  }
}

$fullLayout = @{
  id = 0
  resourcePackages = @(
    @{
      resourcePackage = @{
        name     = "SharedResources"
        type     = 2
        disabled = $false
        items    = @(
          @{ type = 202; path = "BaseThemes/CY18SU07.json"; name = "CY18SU07" }
        )
      }
    },
    @{
      resourcePackage = @{
        name     = "RegisteredResources"
        type     = 1
        disabled = $false
        items    = @(
          @{ type = 100; path = "logo_infnet_pbi.png"; name = "logo_infnet_pbi.png" },
          @{ type = 202; path = "Tema_Infnet.json";    name = "Tema_Infnet.json" }
        )
      }
    }
  )
  sections = @(
    @{
      id = 0
      name = "ReportSectionAnaliseVendas"
      displayName = "Análise de Vendas"
      filters = "[]"
      ordinal = 0
      visualContainers = $visuals
      config = ($sectionConfig | ConvertTo-Json -Depth 20 -Compress)
      displayOption = 1
      width  = 1280
      height = 720
    }
  )
  config  = ($reportConfig  | ConvertTo-Json -Depth 20 -Compress)
  filters = ($reportFilters | ConvertTo-Json -Depth 20 -Compress)
  layoutOptimization = 0
}

$layoutJsonOut = $fullLayout | ConvertTo-Json -Depth 25 -Compress
Set-Content (Join-Path $root "src\layout_gerado.json") -Value $layoutJsonOut -Encoding UTF8

# ------------------------------------------------------------------
# 6. Inject Layout, Theme and Infnet Logo into PBIX Package
# ------------------------------------------------------------------
$zip = [System.IO.Compression.ZipFile]::Open($pbixPath, [System.IO.Compression.ZipArchiveMode]::Update)

function Set-ZipBytes($z, [string]$entryName, [byte[]]$bytes) {
  $old = $z.GetEntry($entryName)
  if ($old) { $old.Delete() }
  $e = $z.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
  $s = $e.Open()
  $s.Write($bytes, 0, $bytes.Length)
  $s.Close()
}

# Remove any PBIR Report/definition/* entries so Power BI Desktop 2.160 loads and auto-upgrades our new Report/Layout!
$pbirEntries = @($zip.Entries | Where-Object { $_.FullName -like "Report/definition/*" })
foreach ($pe in $pbirEntries) { $pe.Delete() }

# Ensure [Content_Types].xml declares /Report/Layout and png/json extensions
$ctXml = '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="" /><Default Extension="png" ContentType="" /><Override PartName="/Version" ContentType="" /><Override PartName="/DiagramLayout" ContentType="" /><Override PartName="/Report/Layout" ContentType="" /><Override PartName="/Settings" ContentType="application/json" /><Override PartName="/Metadata" ContentType="application/json" /><Override PartName="/Report/LinguisticSchema" ContentType="" /><Override PartName="/DataModel" ContentType="" /></Types>'
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
Set-ZipBytes $zip "[Content_Types].xml" ($utf8NoBom.GetBytes($ctXml))

# Report/Layout must be UTF-16 LE without BOM
$utf16NoBom = New-Object System.Text.UnicodeEncoding($false, $false)
Set-ZipBytes $zip "Report/Layout" ($utf16NoBom.GetBytes($layoutJsonOut))

# Registered resources (UTF-8 for JSON, raw bytes for PNG)
Set-ZipBytes $zip "Report/StaticResources/RegisteredResources/Tema_Infnet.json" ($utf8NoBom.GetBytes($themeJson))
Set-ZipBytes $zip "Report/StaticResources/RegisteredResources/logo_infnet_pbi.png" ([System.IO.File]::ReadAllBytes($logoPath))

# Remove SecurityBindings (required whenever Report/Layout is modified externally)
$sb = $zip.GetEntry("SecurityBindings")
if ($sb) { $sb.Delete() }

$zip.Dispose()

Write-Output ("PBIX ATUALIZADO COM SUCESSO: {0} ({1} bytes)" -f $pbixPath, (Get-Item $pbixPath).Length)
Write-Output ("Visuais criados: {0} | Interacoes Filter: {1} | Filtros globais: {2}" -f $visuals.Count, $interactions.Count, $reportFilters.Count)
