using CAT.Net.Repository.CustomTable;
using CAT.NET.DTOs;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace CAT.Net.Services.CustomTable
{
    public class TesterAllCfgService
    {
        private readonly TesterAllCfgRepository _repository;

        public TesterAllCfgService(TesterAllCfgRepository repository)
        {
            _repository = repository;
        }

        public TesterAllCfgService()
        {
            _repository = new TesterAllCfgRepository();
        }

        public async Task<IEnumerable<TesterCfgItemDto>> GetCfgListAsync(string stage)
        {
            if (string.IsNullOrWhiteSpace(stage))
                return Enumerable.Empty<TesterCfgItemDto>();

            var list = (await _repository.GetCfgListAsync(stage.Trim())).ToList();

            // 相容舊資料可能殘留的 Big5 跳脫字元
            foreach (var item in list)
            {
                if (!string.IsNullOrEmpty(item.ConfiDesc))
                {
                    item.ConfiDesc = item.ConfiDesc.Replace("功\\", "功").Replace("\\\\", "\\");
                }
            }

            return list;
        }

        public async Task<int> SaveCfgListAsync(TesterCfgSaveRequest req)
        {
            if (req == null || string.IsNullOrWhiteSpace(req.Stage))
                throw new ArgumentException("Please select stage!!");

            if (req.Items == null || !req.Items.Any())
                throw new ArgumentException("Please check up the CheckBox!");

            string stage = req.Stage.Trim();
            string userId = string.IsNullOrWhiteSpace(req.UserId) ? "SYSTEM" : req.UserId.Trim();

            foreach (var item in req.Items)
            {
                if (string.IsNullOrWhiteSpace(item.ConfiName))
                    throw new ArgumentException("Please input config name!!");

                item.ConfiName = item.ConfiName.Trim().ToUpperInvariant();
            }

            using (var conn = _repository.CreateConnection())
            {
                conn.Open();
                using (var trans = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var item in req.Items)
                        {
                            await _repository.InsertCfgAsync(conn, trans, stage, item, userId);
                        }

                        trans.Commit();
                        return req.Items.Count;
                    }
                    catch
                    {
                        trans.Rollback();
                        throw;
                    }
                }
            }
        }

        public async Task<int> DeleteCfgListAsync(TesterCfgDeleteRequest req)
        {
            if (req == null || string.IsNullOrWhiteSpace(req.Stage))
                throw new ArgumentException("Please select stage!!");

            if (req.Items == null || !req.Items.Any())
                throw new ArgumentException("Please check up the CheckBox!");

            string stage = req.Stage.Trim();

            using (var conn = _repository.CreateConnection())
            {
                conn.Open();
                using (var trans = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var item in req.Items)
                        {
                            await _repository.DeleteCfgAsync(conn, trans, stage, item);
                        }

                        trans.Commit();
                        return req.Items.Count;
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
