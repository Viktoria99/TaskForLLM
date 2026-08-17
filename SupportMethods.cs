using System.Globalization;
using MCalc.Api.Model;
using MCalc.Models;
using MClalc.DataAccess;
using System.Text.RegularExpressions;
using org.mariuszgromada.math.mxparser;

namespace MCalc.Api.Support;

public static class SupportMethods
{
   public static void GetDataFromMetrics(List<MetricForEachUser> metrics, List<MetricsForUser> answer, List<RepDepUser> users, Metric metric, MetricSource metricSource)
        {
            metrics.ForEach(item =>
            {
                var user = item.SystemUserId != Guid.Empty 
                    ? users.FirstOrDefault(x => x.SystemUserId == item.SystemUserId) 
                    : users.FirstOrDefault(x => x.Id == item.UserId);
                
                if (item.SystemUserId == Guid.Empty && item.UserId == 0)
                {
                    user = users.FirstOrDefault(x => x.Name == item.UserName);
                    
                    if (user != null)
                        item.UserId = user.Id;
                }

                if (user == null) return;

                var metricForEachUser = new MetricsForUser();
                
                if (item.SystemUserId != Guid.Empty)
                {
                    metricForEachUser = answer.FirstOrDefault(x => x.SystemUserId == item.SystemUserId) ?? answer.FirstOrDefault(x => x.UserId == item.UserId);
                }
                else
                {
                    metricForEachUser = answer.FirstOrDefault(x => x.UserId == item.UserId);
                }
                
                if (metricForEachUser == null )
                {
                    
                    var metricsForUser = new MetricsForUser
                    {
                        UserId = user.Id,
                        Metrics = new Dictionary<string, dynamic>(),
                        DefaultValue = new List<string>()
                    };

                    metricsForUser.Metrics.Add("userName", user.Name);
                                        
                    if (item.SystemUserId == Guid.Empty)
                    {
                        metricsForUser.Metrics.Add("region", user.Region);
                    }
                    
                    metricsForUser.Metrics.Add("userId", user.Id);
                    
                    if (user.SystemUserId != Guid.Empty)
                    {
                        metricsForUser.Metrics.Add("systemUserId", user.SystemUserId);
                        metricsForUser.SystemUserId = user.SystemUserId;
                    }
                    
                    if (item.ValueType == MetricValueType.defaultValue)
                    {
                        metricsForUser.DefaultValue.Add(metric.Name);
                    }
                    
                    if (metricSource == MetricSource.Sql)
                    {
                     
                        if (metric.MetricRange.Count > 0)
                        {
                            if (metric.StandardValue == 0)
                            {
                                var coefValue = FindRangeCoef(metric.MetricRange, item.MetricsValue);
                                metricsForUser.Metrics.Add(metric.Name, coefValue);
                            }
                            else
                            {
                                var value = item.MetricsValue / metric.StandardValue;
                                var coefValue = FindRangeCoef(metric.MetricRange, value);
                                metricsForUser.Metrics.Add(metric.Name, coefValue);
                            }                            
                        }
                        else
                        {
                            if (metric.MetricCoefs.Count > 0)
                            {
                                var coef = metric.MetricCoefs.FirstOrDefault(x => x.Name == user.Region)!.Value;
                                if (coef != 0)
                                    item.MetricsValue *= coef;
                            }
                            metricsForUser.Metrics.Add(metric.Name,Math.Round(item.MetricsValue, 2) );
                        }
                    }
                    else
                    {
                        metricsForUser.Metrics.Add(metric.Name, metric?.DefaultValue);
                    }        
                    answer.Add(metricsForUser);                                          
                }
                else
                {
                    if (item.ValueType == MetricValueType.defaultValue)
                    {
                        metricForEachUser.DefaultValue.Add(metric.Name);
                    }
                    
                    if (metricSource is MetricSource.Sql or MetricSource.GoogleSheet or MetricSource.Metric)
                    {
                        if (metric.MetricRange.Count > 0)
                        {
                            var value = item.MetricsValue / metric.StandardValue;
                            var coefValue = FindRangeCoef(metric.MetricRange, value);
                            metricForEachUser.Metrics[metric.Name] = coefValue;                                
                        }
                        else
                        {
                            //Этот metricName == "cw2"  нужно убрать после тестирования 2 квартала 2023
                            if (metric.Name == "cw2")
                            {
                                metricForEachUser.Metrics[metric.Name] = item.MetricsValue;
                            }
                            else
                            {
                                metricForEachUser.Metrics[metric.Name] = Math.Round(item.MetricsValue, 2);
                            }                            
                        }
                    }
                    else
                    {
                        if (!metricForEachUser.Metrics.ContainsKey(metric.Name))
                        {
                            metricForEachUser.Metrics.Add(metric.Name, metric?.DefaultValue);
                        }
                    }                     
                }                
            });
        }

   public static List<EstimatedTimeInterval> GetDateFromQuarter(int year, int? quarter = 1)
   {
       var answer = new List<EstimatedTimeInterval>();
       
       if (quarter == 0) return answer;

       var counter = 1;
       
       do
       {
           var monthNumber = counter + 3 * (quarter - 1);
           var dateFrom = new DateTime(year, (int)monthNumber, 1);
           answer.Add(new EstimatedTimeInterval
           {
               DateFrom = dateFrom,
               DateTo = dateFrom.AddMonths(1).AddDays(-1)
           });
           counter++;
           
       } while (counter != 4);

       return answer;
   }

   public static string AddCountToVariables(string formula, int count)
   {
       return Regex.Replace(formula, @"\b([a-zA-Z_]+)\b", match =>
       {
           var variableName = match.Groups[1].Value;
           return variableName + count;
       });
   }

   public static EstimatedTimeInterval GetDateFromMonth(int? year, int? quarter, int? month)
   {
       var answer = new EstimatedTimeInterval();
       
       if (month == null)
       {
           DateTime startDate = new DateTime(DateTime.Now.Year, (int)((quarter - 1) * 3 + 1), 1);
           DateTime endDate = startDate.AddMonths(3).AddDays(-1);
           answer = new EstimatedTimeInterval
           {
               DateFrom = startDate,
               DateTo = endDate
           };
       }
       else
       {
           var mountCount = 3 * (quarter - 1) + month;
           var daysInMonth = DateTime.DaysInMonth(year: DateTime.Now.Year, month: (int)mountCount);
       
           answer = new EstimatedTimeInterval
           {
               DateFrom = new DateTime((int)year, (int)mountCount, 1),
               DateTo = new DateTime((int)year, (int)mountCount,daysInMonth)
           };
       }
        
       return answer;
   }

   public static EstimatedTimeInterval ConvertDate(string? from, string? to)
   {
       var fromDate = from != null ? DateTime.Parse(from) : DateTime.MinValue;
       var fromTo = to != null ? DateTime.Parse(to) : DateTime.MaxValue;
       return new EstimatedTimeInterval
       {
           DateFrom = fromDate,
           DateTo = fromTo
       };
   }

   public static double FindRangeCoef(List<MetricRange> metricRange, double? coef)
   {
       double answer = 1;
       
       metricRange.ForEach(range =>
       {
            var minValue = range.RangeFrom ?? double.NegativeInfinity;
            var maxValue = range.RangeTo ?? double.PositiveInfinity;
            
            if (coef > minValue && coef <= maxValue)
                answer = range.ResultValue;
       });
       
       return answer;
   }   
        
   public static void FillMetricsDefaultValue(List<RepDepUser> users, List<MetricForEachUser> metricsForEachUsers, Metric metric)
        {
            users.ForEach(user =>
            {
                var item = user.SystemUserId != Guid.Empty 
                    ? metricsForEachUsers.FirstOrDefault(item => item.SystemUserId == user.SystemUserId) 
                    : metricsForEachUsers.FirstOrDefault(item => item.UserId == user.Id); 
                
                if (item == null)
                {
                    metricsForEachUsers.Add(new MetricForEachUser
                    {
                        UserId = user.Id,
                        ValueType = MetricValueType.defaultValue,
                        MetricsValue = (double)metric.DefaultValue
                    });  
                }
            });
            
        }

   public static void FillMetricsDefaultValueByUserName(List<RepDepUser> users, List<MetricForEachUser> metricsForEachUsers, Metric metric)
   {
       users.ForEach(user =>
       {
           var item = metricsForEachUsers.FirstOrDefault(item => item.UserName == user.Name); 
                
           if (item == null)
           {
               metricsForEachUsers.Add(new MetricForEachUser
               {
                   UserId = user.Id,
                   ValueType = MetricValueType.defaultValue,
                   MetricsValue = (double)metric.DefaultValue
               });  
           }
       });
   }

   public static FormulaData GetFormulaAndVariablesFromQueryWithMonthNumber(string formula, int monthCount)
   {
       var answer = new FormulaData
       {
           Variables = new List<string>()
       };
       
       const string pattern = @"\[(.*?)\]\[monthnumber\]";
       var regex = new Regex(pattern);
       var matches = regex.Matches(formula);
       foreach (Match match in matches)
       {
           if (!match.Success) continue;
           var variable = match.Groups[1].Value;
           answer.Variables.Add(variable + monthCount);
       }
       var replacedFormula = ReplaceMonthNumber(formula, monthCount);

       answer.Formula = RemoveBrackets(replacedFormula);
       return answer;
   }

   public static FormulaData GetFormulaAndVariablesFromQuery(string formula)
   {
       var answer = new FormulaData
       {
           Variables = new List<string>()
       };
       
       const string pattern = @"\[(.*?)\]";
       var regex = new Regex(pattern);
       var matches = regex.Matches(formula);
       foreach (Match match in matches)
       {
           if (!match.Success) continue;
           var variable = match.Groups[1].Value;
           answer.Variables.Add(variable);
       }
       
       answer.Formula = RemoveBrackets(formula);
       return answer;
   }
   
   public static string UpdateFormulaWithCount(string formula, List<string> variables, int count)
   {
       foreach (string variable in variables)
       {
           var pattern = @"\b" + Regex.Escape(variable) + @"\b";
           var replacement = (Int32.TryParse(variable, out int result)) ? (result + count).ToString() : (variable + count).ToString(); 
           formula = Regex.Replace(formula, pattern, replacement);
       }
       return formula;
   }

   private static string ReplaceMonthNumber(string formula, int monthCount)
   {
       const string pattern = @"\[monthnumber\]";
       var replacement = monthCount.ToString();
       var replacedFormula = Regex.Replace(formula, pattern, replacement);

       return replacedFormula;
   }
   
   private static string RemoveBrackets(string input)
   {
       // Регулярное выражение для удаления символов [ и ]
       string pattern = @"[\[\]]";
       string cleanedString = Regex.Replace(input, pattern, "");

       return cleanedString;
   }
   
   public static Dictionary<string, dynamic> FilterMetricsByNeededKey(
       Dictionary<string, dynamic> metrics,
       List<string> neededKeys)
   {
       Dictionary<string, dynamic> filteredMetrics = metrics
           .Where(kvp => neededKeys.Contains(kvp.Key))
           .ToDictionary(kvp => kvp.Key, kvp => kvp.Value);

       return filteredMetrics;
   }
   
   public static void AddGlobalSqlMetrics(List<MetricForEachUser> metricsFromSql, Metric metric, List<RepDepUser> users, List<MetricsForUser> data)
   {            
       GetDataFromMetrics(metricsFromSql, data, users, metric, MetricSource.Sql);
       var idWithMetrics = data.Select(x => x.UserId).ToList();
       var allIds = users.Select(x => x.Id).ToList();
       var idWithoutMetrics = allIds.Except(idWithMetrics).ToList();
       idWithoutMetrics.ForEach(id =>
       {
           if (data.FirstOrDefault(x => x.UserId == id) == null)
           {
               var user = new MetricsForUser
               {
                   UserId = id,
                   DefaultValue = new List<string>(),
                   Metrics = new Dictionary<string, dynamic>()                                             
               };
                    
               user.Metrics.Add("userName", users.FirstOrDefault(x=>x.Id == id).Name);
               user.Metrics.Add("userId", users.FirstOrDefault(x=>x.Id == id).Id);
               user.Metrics.Add("region", users.FirstOrDefault(x =>x.Id == id).Region);
               user.DefaultValue.Add(metric.Name);
               user.Metrics.Add(metric.Name, metric?.DefaultValue);
               data.Add(user);
           }
           else
           {
               data.FirstOrDefault(x=> x.UserId == id).Metrics.Add(metric.Name, metric?.DefaultValue);
           }
       });
   }

   public static void AddMetricsDataFromMetricSourceMetric(List<MetricsForUser> data, Metric metric, List<RepDepUser> users, bool moreThenOneMonth, int count)
   {
       data.ForEach(item =>
       {
           var formula = GetFormulaAndVariablesFromQuery(metric.Query);
           var arguments = new List<Argument>();
           var variables = formula.Variables;
           var formulaForCount = formula.Formula;
           if (moreThenOneMonth)
           {
               formulaForCount = UpdateFormulaWithCount(formula.Formula, variables, count);
               variables = formula.Variables.Select(variable => variable + count).ToList();
           }

           
           var neededMetrics =
               FilterMetricsByNeededKey(item.Metrics, variables);
                                             
           foreach (var keyValuePair in neededMetrics)
           {
               var argument = new Argument(keyValuePair.Key, keyValuePair.Value);
               arguments.Add(argument);
           }
           var ex = new Expression(formulaForCount, arguments.ToArray());
           var calculationResult = ex.calculate();
           calculationResult = Math.Round(calculationResult, 2);
           if (double.IsNaN(calculationResult))
           {
               calculationResult = 0;
           }
                                             
           if (metric.MetricRange.Count > 0)
           {
               var value = calculationResult / metric.StandardValue;
               if (value != 0)
               {
                   var coefValue = SupportMethods.FindRangeCoef(metric.MetricRange, value);
                   calculationResult =  coefValue;
               }
               else
               {
                   calculationResult = (double)metric.DefaultValue;
               }
           }
           
           if (metric.MetricCoefs.Count > 0)
           {
               var region = users.FirstOrDefault(x => x.Id == item.UserId)?.Region;

               if (region != null)
               { 
                   var coef = metric.MetricCoefs.FirstOrDefault(x=> x.Name == region)!.Value;  
                   
                   if (coef != 0)
                       calculationResult *= coef;
               }               
               
           }

           item.Metrics.Add(metric.Name, calculationResult);
       });
   }

   public static void AddGlobalMetricsDataFromMetricSource(List<MetricsForUser> data, Metric metric, bool moreThenOneMonth, int count)
   {
       var countArguments = 0;
       var sum = 0;
        data.ForEach(item =>
        {
            var formula = GetFormulaAndVariablesFromQuery(metric.Query);
            var variables = formula.Variables;
            
            if (moreThenOneMonth)
            {
                variables = formula.Variables.Select(variable => variable + count).ToList();
            }
           
            var neededMetrics =
                FilterMetricsByNeededKey(item.Metrics, variables);
                                                         
            foreach (var keyValuePair in neededMetrics)
            {
                if (keyValuePair.Value == 0) continue;
                sum += keyValuePair.Value;
                countArguments++;                
            }
        });
        
        data.ForEach(item =>
        {
            if (countArguments == 0)
            {
                item.Metrics.Add(metric.Name, 0);
            }
            else
            {
                item.Metrics.Add(metric.Name,sum/countArguments);
            }
        });             
   }
   public static List<EstimatedTimeInterval> GetMonthIntervals(DateTime fromDate, DateTime toDate)
   {
       List<EstimatedTimeInterval> intervals = new List<EstimatedTimeInterval>();

       DateTime currentDate = fromDate.Date;
       while (currentDate <= toDate)
       {
           DateTime firstDayOfMonth = new DateTime(currentDate.Year, currentDate.Month, 1);
           DateTime lastDayOfMonth = firstDayOfMonth.AddMonths(1).AddDays(-1);

           intervals.Add(new EstimatedTimeInterval
           {
               DateFrom = firstDayOfMonth,
               DateTo = lastDayOfMonth
           });

           currentDate = firstDayOfMonth.AddMonths(1);
       }

       return intervals;
   }
   
   public static int GetQuarterNumber(DateTime fromDate, DateTime toDate)
   {
       
       int startQuarter = (fromDate.Month - 1) / 3 + 1;
       int endQuarter = (toDate.Month - 1) / 3 + 1;

       
       if (startQuarter == endQuarter)
       {
           return startQuarter;
       }       
       else
       {
           return startQuarter;
       }
   }

   public static string GetMonthName(DateTime fromDate)
   {
       CultureInfo culture = new CultureInfo("ru-RU");
       return culture.DateTimeFormat.GetMonthName(fromDate.Month);
   }
}