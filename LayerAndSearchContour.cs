using Corel.Interop.VGCore;
using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Application = Corel.Interop.VGCore.Application;
using corel = Corel.Interop.VGCore;

namespace SummaBarcodeCreater
{
 
    public class LayerAndSearchContour
    {
        public Application corelApp;
        public Layer prnt;
        public List<string> rzk_all = new List<string>();
        public Layer metk_sum;
        public Layer metk_g;
        public Layer brk;
        public Layer nmDoc;
        public string[] alllayersNames;
        public ShapeRange r;
        public ShapeRange cut;
        public Settings settings;
        public Define_per define_per;
        public Dictionary<int, string> ColorContour = new Dictionary<int, string>();
        public LayerAndSearchContour CreateLayer(Application app,Settings settings,Define_per define_per)
        {
                this.settings = settings;
                this.define_per = define_per;
                this.corelApp = app;
                this.r = define_per.allShapes;
                alllayersNames = new string[0];
                var layers = define_per.ActPage.Layers;
                define_per.corelDoc.Unit = corel.cdrUnit.cdrMillimeter;

                prnt = GetOrCreateLayer("печать");
                metk_sum = GetOrCreateLayer("метки summa");
                brk = GetOrCreateLayer("баркод");
                define_per.allShapes.MoveToLayer(prnt);
                    var layersToDelete = new System.Collections.Generic.List<Layer>();

                    foreach (Layer lr in layers)
                    {
                        bool isPluginLayer = false;

                        foreach (string name in alllayersNames)
                        {
                            if (lr.Name == name|| lr.IsGuidesLayer)
                            {
                                isPluginLayer = true;
                                break;
                            }
                        }

                        if (!isPluginLayer)
                        {
                            layersToDelete.Add(lr);
                        }
                    }
                    foreach (Layer lr in layersToDelete)
                    {
                        lr.Delete();
                    }


            
            //ищем контур по имени спотового цвета абриса
            for(int i = 1;i < settings.CuttingLayers.Count;i++)
            {
                foreach (string color in settings.CuttingLayers[i].color_name)
                {
                    cut = define_per.ActPage.Shapes.FindShapes(Query: "@outline.color.name='" + color + "'");
                    if (cut != null)
                    {
                        Layer rzk = GetOrCreateLayer(name_lr(settings.CuttingLayers[i].tool));
                        cut.MoveToLayer(rzk);
                        ColorContour.Add(i, color);
                        rzk_all.Add(name_lr(settings.CuttingLayers[i].tool));
                        string name_lr(int tl)
                        {
                            switch (tl)
                            {
                                case 1: return "Флюгерный нож/Тангенциальный нож";
                                case 2: return "Перо/Шариковая ручка";
                                case 3: return "Пробойник";
                                case 4: return "n/a";
                                case 5: return "Резка Flex(быстрый режим)";
                                case 6: return "Резка Flex(точный режим)";
                                case 7: return "Дополнительная ручка(только S-class с адаптером)";
                                default: return "";
                            }
                        }
                    }

                }
                
               
            }
            int klv_shp = 0;
            foreach (string rzk in rzk_all)
            {
                klv_shp = klv_shp + layers.Find(rzk).Shapes.Count;
            }
                if (klv_shp == 0)
                {
                    return null;
                }
                else
                {
                    //добавляем слой с именем документа, если включена такая настройка
                    if (settings.doc_name == true) //создаём название документа
                    {
                        nmDoc = define_per.ActPage.CreateLayer("Имя документа");
                        Shape nameText = nmDoc.CreateParagraphText(
                            0,
                            12,
                            r.SizeWidth,
                            0,
                              define_per.DocName,
                              cdrTextLanguage.cdrEnglishUS,
                              cdrTextCharSet.cdrCharSetDefault,
                              "Arial",
                              12,
                              cdrTriState.cdrFalse, cdrTriState.cdrFalse);
                        nameText.ConvertToCurves();
                        nameText.Fill.UniformColor.CMYKAssign(0, 0, 0, 40);
                        nameText.RightX = r.RightX;
                        nameText.BottomY = r.TopY + 2;
                        r.Add(nameText);
                    }
                }

                return this;
            
        }
        private Layer GetOrCreateLayer(string name)
        {
            Layer layer = define_per.ActPage.Layers.Find(name);

            if (layer == null)
            layer = define_per.ActPage.CreateLayer(name);
            Array.Resize(ref alllayersNames, alllayersNames.Length + 1);
            alllayersNames[alllayersNames.Length - 1] = layer.Name;
            return layer;
        }
    }
}
