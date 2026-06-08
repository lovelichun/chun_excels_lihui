package com.example.model;



import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.math.BigDecimal;
import java.time.LocalDate;

import cn.hutool.core.annotation.Alias;


/**
 * 强茂交期数据属性，对应 Excel 采购未交明细列。
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
public class OldQiangMao extends BaseOrder {


    @Alias("物料号")
    private String materialNo;

    @Alias("預進日期")
    private LocalDate expectedArrivalDate;

    @Alias("交期回复更新")
    protected LocalDate latestDeliveryDate;
}