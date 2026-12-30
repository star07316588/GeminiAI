using CAT.Net.Repository.CustomTable;
using CAT.NET.DTOs;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace CAT.Net.Services.CustomTable
{
    public class FviCfgValueService
    {
        private readonly FviCfgValueRepository _repository;

        public FviCfgValueService(FviCfgValueRepository repository)
        {
            _repository = repository;
        }

        public FviCfgValueService()
        {
            _repository = new FviCfgValueRepository();
        }

        public async Task<IEnumerable<string>> GetEqType2Async(string stage)
        {
            if (string.IsNullOrWhiteSpace(stage))
                return Enumerable.Empty<string>();

            return await _repository.GetEqType2Async(stage.Trim());
        }

        public async Task<IEnumerable<string>> GetEqIdsAsync(string eqType2)
        {
            if (string.IsNullOrWhiteSpace(eqType2))
                return Enumerable.Empty<string>();

            return await _repository.GetEqIdsAsync(eqType2.Trim());
        }

        // 對應原 VB6 cboEqId_Click：先補齊缺少的 ConfiName，再查回完整清單
        public async Task<IEnumerable<FviCfgValueItemDto>> GetCfgValuesAsync(FviCfgValueQueryRequest req)
        {
            if (req == null || string.IsNullOrWhiteSpace(req.Stage) ||
                string.IsNullOrWhiteSpace(req.EqType2) || string.IsNullOrWhiteSpace(req.EqId))
            {
                return Enumerable.Empty<FviCfgValueItemDto>();
            }

            string stage = req.Stage.Trim();
            string eqType2 = req.EqType2.Trim();
            string eqId = req.EqId.Trim();
            string userId = string.IsNullOrWhiteSpace(req.UserId) ? "SYSTEM" : req.UserId.Trim();

            using (var conn = _repository.CreateConnection())
            {
                conn.Open();
                using (var trans = conn.BeginTransaction())
                {
                    try
                    {
                        var missingNames = (await _repository.GetMissingCfgNamesAsync(conn, trans, stage, eqType2, eqId)).ToList();
                        foreach (var name in missingNames)
                        {
                            await _repository.InsertMissingCfgNameAsync(conn, trans, stage, eqType2, eqId, name, userId);
                        }

                        var list = (await _repository.GetCfgValuesAsync(conn, trans, stage, eqType2, eqId)).ToList();
                        trans.Commit();
                        return list;
                    }
                    catch
                    {
                        trans.Rollback();
                        throw;
                    }
                }
            }
        }

        // 對應原 VB6 UpdateTblFviConfiValue：僅更新 OriginalValue != ConfiValue 的資料
        public async Task<int> UpdateCfgValuesAsync(FviCfgValueUpdateRequest req)
        {
            if (req == null || string.IsNullOrWhiteSpace(req.Stage))
                throw new ArgumentException("Please select stage!!");
            if (string.IsNullOrWhiteSpace(req.EqType2))
                throw new ArgumentException("Please select EqType2!!");
            if (string.IsNullOrWhiteSpace(req.EqId))
                throw new ArgumentException("Please select EqId!!");
            if (req.Items == null || !req.Items.Any())
                return 0;

            string stage = req.Stage.Trim();
            string eqType2 = req.EqType2.Trim();
            string eqId = req.EqId.Trim();
            string userId = string.IsNullOrWhiteSpace(req.UserId) ? "SYSTEM" : req.UserId.Trim();

            var dirtyItems = req.Items
                .Where(x => !string.Equals(x.OriginalValue ?? string.Empty, x.ConfiValue ?? string.Empty, StringComparison.Ordinal))
                .ToList();

            if (!dirtyItems.Any())
                return 0;

            using (var conn = _repository.CreateConnection())
            {
                conn.Open();
                using (var trans = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var item in dirtyItems)
                        {
                            string newVal = (item.ConfiValue ?? string.Empty).ToUpperInvariant();
                            await _repository.UpdateCfgValueAsync(conn, trans, stage, eqType2, eqId, item.ConfiName, newVal, userId);
                        }

                        trans.Commit();
                        return dirtyItems.Count;
                    }
                    catch
                    {
                        trans.Rollback();
                        throw;
                    }
                }
            }
        }
    }
}
